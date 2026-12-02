"""Audited Nordics Base-only evaluator, including Denmark/Sweden/Norway reports.

Only Base is opened at runtime. The bundled specification contains the original
formulas, labels and calendar definitions, never KPI cached answers. Historical
balances, the manual refund exception and FX rates must be supplied explicitly.
This is deliberately a closed formula subset for the audited Nordics template.
"""
from __future__ import annotations

from bisect import bisect_left, bisect_right
from calendar import monthrange
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP, localcontext
from functools import lru_cache
from importlib.resources import files
import json
from pathlib import Path
import re
import warnings

import openpyxl
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.styles.numbers import is_date_format
from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.utils.datetime import from_excel, to_excel

from .reader import BaseDataError, normalize_header, parse_date, parse_number

ZERO = Decimal(0)
FIXED_ROWS = (5, 16638)
FIELDS = {'B': 'amount_eur', 'C': 'positive_date', 'E': 'decision_status',
          'F': 'country', 'G': 'amount_local'}
ALIASES = {
    'amount_eur': ('Amount in euro', 'Amount in EUR', 'Amount EUR', 'Montant en euro', 'Montant en euros'),
    'positive_date': ('Date of positive balance', 'Date de solde créditeur', 'Date du solde créditeur'),
    'decision_status': ('Decision status', 'Statut de décision', 'Statut de la décision'),
    'country': ('Country', 'Pays'),
    'amount_local': ('Amount in local currency', 'Local currency amount', 'Montant en devise locale'),
}


def _json(value):
    if isinstance(value, Decimal):
        return int(value) if value == value.to_integral_value() else float(value)
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if isinstance(value, dict):
        return {key: _json(item) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [_json(item) for item in value]
    return value


@lru_cache(maxsize=1)
def load_nordics_rules():
    return json.loads(files('positive_balance_kpi').joinpath('data/nordics_rules.json').read_text(encoding='utf-8'))


@dataclass(frozen=True)
class _Missing:
    inputs: tuple[str, ...]
    reason: str = 'missing_explicit_input'


@dataclass(frozen=True)
class _Error:
    code: str
    detail: str = ''


@dataclass(frozen=True)
class _Range:
    sheet: str
    address: str


def _problem(values):
    missing = set()
    error = None
    for value in values:
        if isinstance(value, _Missing):
            missing.update(value.inputs)
        elif isinstance(value, _Error) and error is None:
            error = value
    # Missing business inputs must never be swallowed as an Excel error/zero.
    return _Missing(tuple(sorted(missing))) if missing else error


def _number(value):
    if isinstance(value, (_Missing, _Error)):
        return value
    if value is None or value == '':
        return ZERO
    if isinstance(value, bool):
        return Decimal(int(value))
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    return _Error('#VALUE!', 'Expected a numeric formula operand')


def _text(value):
    if value is None:
        return ''
    if isinstance(value, bool):
        return 'TRUE' if value else 'FALSE'
    if isinstance(value, Decimal):
        text = str(int(value)) if value == value.to_integral_value() else format(value, 'f').rstrip('0').rstrip('.')
        # The audited workbook's formula-built Kr labels use a decimal comma.
        return text.replace('.', ',')
    return str(value)


class _Parser:
    """Parse a restricted Excel expression to data; never execute Python text."""
    PRECEDENCE = {'=': 1, '<>': 1, '<': 1, '<=': 1, '>': 1, '>=': 1,
                  '&': 2, '+': 3, '-': 3, '*': 4, '/': 4}

    def __init__(self, formula):
        self.tokens = [t for t in Tokenizer(formula).items if t.type != 'WHITE-SPACE']
        self.position = 0

    def peek(self):
        return self.tokens[self.position] if self.position < len(self.tokens) else None

    def take(self):
        token = self.peek()
        if token is None:
            raise ValueError('Unexpected end of audited formula')
        self.position += 1
        return token

    def parse(self):
        node = self.expression()
        if self.peek() is not None:
            raise ValueError('Unsupported formula token: ' + self.peek().value)
        return node

    def expression(self, minimum=0):
        token = self.take()
        if token.type == 'OPERATOR-PREFIX' and token.value in ('+', '-'):
            node = ('unary', token.value, self.expression(5))
        elif token.type == 'PAREN' and token.subtype == 'OPEN':
            node = self.expression()
            close = self.take()
            if close.type != 'PAREN' or close.subtype != 'CLOSE':
                raise ValueError('Unbalanced formula parentheses')
        elif token.type == 'FUNC' and token.subtype == 'OPEN':
            args = []
            if not (self.peek() and self.peek().type == 'FUNC' and self.peek().subtype == 'CLOSE'):
                while True:
                    # The source contains IF(condition, value,) with an
                    # explicitly omitted last argument. Excel treats it as 0.
                    if self.peek() and (self.peek().type == 'SEP' or
                                        self.peek().type == 'FUNC' and self.peek().subtype == 'CLOSE'):
                        args.append(('literal', ZERO))
                    else:
                        args.append(self.expression())
                    if self.peek() and self.peek().type == 'SEP':
                        self.take()
                    else:
                        break
            close = self.take()
            if close.type != 'FUNC' or close.subtype != 'CLOSE':
                raise ValueError('Unclosed function')
            node = ('function', token.value[:-1].upper().removeprefix('_XLFN.'), tuple(args))
        elif token.type == 'OPERAND':
            if token.subtype == 'NUMBER':
                node = ('literal', Decimal(token.value))
            elif token.subtype == 'TEXT':
                node = ('literal', token.value[1:-1].replace('""', '"'))
            elif token.subtype == 'LOGICAL':
                node = ('literal', token.value == 'TRUE')
            elif token.subtype == 'ERROR':
                node = ('literal', _Error(token.value))
            elif token.subtype == 'RANGE':
                node = ('reference', token.value)
            else:
                raise ValueError('Unsupported operand type: ' + token.subtype)
        else:
            raise ValueError('Unsupported formula token: ' + token.value)
        while self.peek() and self.peek().type == 'OPERATOR-INFIX':
            op = self.peek().value
            precedence = self.PRECEDENCE.get(op)
            if precedence is None:
                raise ValueError('Unsupported operator: ' + op)
            if precedence < minimum:
                break
            self.take()
            node = ('binary', op, node, self.expression(precedence + 1))
        return node


@lru_cache(maxsize=3000)
def _parse(formula):
    return _Parser(formula).parse()


def _criterion(value):
    if isinstance(value, Decimal):
        return '=', value
    match = re.fullmatch(r'(<=|>=|<>|<|>|=)?(.*)', str(value), re.S)
    op, raw = match.group(1) or '=', match.group(2)
    if raw:
        try:
            parsed = parse_number(raw)
            if parsed is not None:
                return op, parsed
        except BaseDataError:
            pass
        if re.fullmatch(r'\d{1,2}/\d{1,2}/\d{4}', raw):
            return op, Decimal(str(to_excel(datetime.strptime(raw, '%d/%m/%Y'))))
    if op not in ('=', '<>'):
        raise ValueError('Unsupported text inequality in Nordics criteria: ' + raw)
    return op, raw.casefold()


def _compare(left, op, right):
    if isinstance(right, Decimal) and not isinstance(left, Decimal):
        return False
    if isinstance(right, str):
        left = '' if left is None else str(left).casefold()
    if op == '=':
        return left == right
    if op == '<>':
        return left != right
    if op == '<':
        return left < right
    if op == '<=':
        return left <= right
    if op == '>':
        return left > right
    if op == '>=':
        return left >= right
    raise ValueError(op)


class _Index:
    """Prefix sums over distinct dates or amounts, not retained customer rows."""
    def __init__(self, points):
        self.keys = sorted(points)
        self.count, self.eur, self.local = [0], [ZERO], [ZERO]
        for key in self.keys:
            n, eur, local = points[key]
            self.count.append(self.count[-1] + n)
            self.eur.append(self.eur[-1] + eur)
            self.local.append(self.local[-1] + local)

    def query(self, criteria, measure):
        start, end = 0, len(self.keys)
        for op, value in criteria:
            if not isinstance(value, Decimal):
                raise ValueError('Numeric index requires numeric criteria')
            if op == '>':
                start = max(start, bisect_right(self.keys, value))
            elif op == '>=':
                start = max(start, bisect_left(self.keys, value))
            elif op == '<':
                end = min(end, bisect_left(self.keys, value))
            elif op == '<=':
                end = min(end, bisect_right(self.keys, value))
            elif op == '=':
                start = max(start, bisect_left(self.keys, value))
                end = min(end, bisect_right(self.keys, value))
            else:
                raise ValueError('Unsupported disjoint numeric criterion')
        if start >= end:
            return ZERO
        values = self.count if measure == 'count' else self.eur if measure == 'B' else self.local
        return Decimal(values[end] - values[start])


class _Bucket:
    def __init__(self):
        self.count = 0
        self.sums = {'B': ZERO, 'G': ZERO}
        self.numeric_counts = Counter()
        self.date_points = {}
        self.amount_points = {'B': {}, 'G': {}}

    @staticmethod
    def add_point(points, key, eur, local):
        point = points.setdefault(key, [0, ZERO, ZERO])
        point[0] += 1
        point[1] += eur or ZERO
        point[2] += local or ZERO

    def add(self, eur, local, serial, *, amount_index):
        self.count += 1
        for column, value in [('B', eur), ('G', local), ('C', serial)]:
            if value is not None:
                self.numeric_counts[column] += 1
        self.sums['B'] += eur or ZERO
        self.sums['G'] += local or ZERO
        if serial is not None:
            self.add_point(self.date_points, serial, eur, local)
        if amount_index:
            if eur is not None:
                self.add_point(self.amount_points['B'], eur, eur, local)
            if local is not None:
                self.add_point(self.amount_points['G'], local, eur, local)

    def finish(self):
        self.date_index = _Index(self.date_points)
        self.amount_indexes = {key: _Index(points) for key, points in self.amount_points.items()}
        del self.date_points, self.amount_points


class _BaseIndex:
    def __init__(self, path, parameters):
        self.buckets, self.answers = {}, {}
        self.issues = []
        self.metadata = {'sheets_read': ['Base'], 'header_row': None, 'data_rows': 0,
                         'ignored_workbook_metadata_warnings': [], 'logical_columns': {},
                         'date_input_policy': 'Preserve Excel storage type: native dates/numeric serials participate in numeric date criteria; date-like text does not.'}
        self.statistics = {'records': 0, 'amount_eur_sum': ZERO,
                           'local_amount_sums_by_country': defaultdict(lambda: ZERO),
                           'valid_positive_dates': 0, 'blank_positive_dates': 0,
                           'text_positive_dates': 0, 'text_positive_date_examples': [],
                           'error_positive_dates': 0, 'blank_eur_amounts': 0,
                           'blank_local_amounts': 0, 'outside_fixed_range_records': 0,
                           'non_midnight_dates': 0,
                           'status_counts': Counter(), 'country_counts': Counter()}
        self._read(path, parameters)
        for bucket in self.buckets.values():
            bucket.finish()

    def _read(self, path, parameters):
        aliases = {key: {normalize_header(s) for s in values} for key, values in ALIASES.items()}
        column_map = parameters.get('column_map') or {}
        unknown = set(column_map) - set(ALIASES)
        if unknown:
            raise BaseDataError('Unknown Nordics column-map fields: ' + ', '.join(sorted(unknown)))
        for key, value in column_map.items():
            aliases[key] = {normalize_header(value)}
        explicit_header = parameters.get('header_row')
        if explicit_header is not None and (isinstance(explicit_header, bool) or not isinstance(explicit_header, int) or explicit_header < 1):
            raise BaseDataError('header_row must be a positive integer')
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter('always')
            workbook = openpyxl.load_workbook(path, read_only=True, data_only=False, keep_links=False)
        for warning in caught:
            if str(warning.message).startswith('Print area cannot be set to Defined name:'):
                self.metadata['ignored_workbook_metadata_warnings'].append(str(warning.message))
            else:
                warnings.warn_explicit(warning.message, warning.category, warning.filename, warning.lineno)
        try:
            if 'Base' not in workbook.sheetnames:
                raise BaseDataError('Nordics calculation requires a Base worksheet')
            sheet = workbook['Base']
            sheet.reset_dimensions()
            mapping = None
            for row_number, row in enumerate(sheet.iter_rows(), start=1):
                if mapping is None:
                    if explicit_header is not None and row_number != explicit_header:
                        continue
                    candidates = {key: [i for i, cell in enumerate(row)
                                       if normalize_header(cell.value) in names] for key, names in aliases.items()}
                    if all(candidates.values()):
                        duplicates = [key for key, matches in candidates.items() if len(matches) != 1]
                        if duplicates:
                            raise BaseDataError('Duplicate Nordics headers: ' + ', '.join(duplicates))
                        mapping = {key: matches[0] for key, matches in candidates.items()}
                        self.metadata['header_row'] = row_number
                        self.metadata['logical_columns'] = {
                            field: {'index': index + 1, 'letter': get_column_letter(index + 1),
                                    'header': row[index].value} for field, index in mapping.items()}
                        continue
                    if explicit_header is not None:
                        raise BaseDataError('Missing Nordics headers: ' + ', '.join(key for key, v in candidates.items() if not v))
                    if row_number >= 10000:
                        raise BaseDataError('Nordics headers not found in first 10000 rows; set header_row explicitly')
                    continue
                selected = {key: row[index] if index < len(row) else None for key, index in mapping.items()}
                values = {key: cell.value if cell is not None else None for key, cell in selected.items()}
                if not any(value is not None and value != '' for value in values.values()):
                    continue
                for field, cell in selected.items():
                    if cell is not None and cell.data_type == 'f':
                        raise BaseDataError(f'Formula inputs are unsupported: Base row {row_number}, {field}')
                    if cell is not None and cell.data_type == 'e' and field != 'positive_date':
                        raise BaseDataError(f'Excel error in Base row {row_number}, {field}: {cell.value}')
                try:
                    eur = parse_number(values['amount_eur'])
                    local = parse_number(values['amount_local'])
                    date_cell = selected['positive_date']
                    if date_cell is not None and date_cell.data_type == 'e':
                        positive_date = None
                        self.statistics['error_positive_dates'] += 1
                    elif isinstance(values['positive_date'], str) and values['positive_date'] != '':
                        # Excel's numeric date comparisons and COUNT do not
                        # convert stored text dates to numeric serials. Keep
                        # that distinction even for readable ISO/French text.
                        positive_date = None
                        self.statistics['text_positive_dates'] += 1
                        examples = self.statistics['text_positive_date_examples']
                        example = values['positive_date'][:120]
                        if example not in examples and len(examples) < 5:
                            examples.append(example)
                    else:
                        positive_date = parse_date(values['positive_date'], workbook.epoch)
                        self.statistics['valid_positive_dates' if positive_date is not None else 'blank_positive_dates'] += 1
                    serial = Decimal(str(to_excel(positive_date))) if positive_date is not None else None
                    if positive_date is not None and positive_date.time() != datetime.min.time():
                        self.statistics['non_midnight_dates'] += 1
                    status = values['decision_status']
                    country = values['country']
                    if status is not None and not isinstance(status, str):
                        raise BaseDataError('Decision status must be text or blank')
                    if country is not None and not isinstance(country, str):
                        raise BaseDataError('Country must be text or blank')
                    status, country = (status or '').casefold(), (country or '').casefold()
                except BaseDataError as exc:
                    raise BaseDataError(f'Base row {row_number}: {exc}') from exc
                inside = FIXED_ROWS[0] <= row_number <= FIXED_ROWS[1]
                key = inside, country, status
                if key not in self.buckets:
                    self.buckets[key] = _Bucket()
                bucket = self.buckets[key]
                bucket.add(eur, local, serial, amount_index=(status == ''))
                self.statistics['records'] += 1
                self.statistics['amount_eur_sum'] += eur or ZERO
                # Local amounts across DKK/SEK/NOK are never added into one
                # misleading monetary total.
                self.statistics['local_amount_sums_by_country'][country] += local or ZERO
                self.statistics['blank_eur_amounts'] += eur is None
                self.statistics['blank_local_amounts'] += local is None
                self.statistics['outside_fixed_range_records'] += not inside
                self.statistics['status_counts'][status] += 1
                self.statistics['country_counts'][country] += 1
            if mapping is None:
                raise BaseDataError('Required Nordics Base headers were not found')
            self.metadata['data_rows'] = self.statistics['records']
            self.metadata['date_system'] = '1904' if workbook.epoch.year == 1904 else '1900'
        finally:
            workbook.close()
        if self.statistics['outside_fixed_range_records']:
            self.issues.append({'code': 'NORDICS_FIXED_RANGE_EXCLUDES_ROWS', 'severity': 'warning',
                                'count': self.statistics['outside_fixed_range_records'],
                                'message': 'Some records lie outside literal source rows 5:16638. Bounded formulas exclude them; whole-column formulas retain them.'})
        if self.metadata['header_row'] != 4:
            self.issues.append({'code': 'NORDICS_HEADER_MOVED', 'severity': 'warning',
                                'message': 'Headers were mapped by name. Literal source row boundaries 5:16638 remain physical row boundaries and were not shifted.'})
        if self.statistics['error_positive_dates'] or self.statistics['blank_positive_dates']:
            self.issues.append({'code': 'NORDICS_UNAVAILABLE_DATES', 'severity': 'warning',
                                'message': 'Blank/error dates are excluded from numeric date criteria, while eligible amount-only results retain their rows.',
                                'errors': self.statistics['error_positive_dates'], 'blanks': self.statistics['blank_positive_dates']})
        if self.statistics['text_positive_dates']:
            self.issues.append({'code': 'NORDICS_TEXT_DATES_EXCLUDED', 'severity': 'warning',
                                'count': self.statistics['text_positive_dates'],
                                'examples': self.statistics['text_positive_date_examples'],
                                'message': 'Stored Excel text dates do not match numeric date criteria or COUNT. Their records remain eligible for amount-only/country-only formulas; no text-to-date conversion was inferred.'})
        if self.statistics['blank_eur_amounts'] or self.statistics['blank_local_amounts']:
            self.issues.append({'code': 'NORDICS_BLANK_AMOUNTS', 'severity': 'warning',
                                'eur': self.statistics['blank_eur_amounts'],
                                'local': self.statistics['blank_local_amounts'],
                                'message': 'Blank amounts contribute no money to sums; their rows can still contribute to eligible date/country counts.'})
        if self.statistics['non_midnight_dates']:
            self.issues.append({'code': 'NORDICS_TIMESTAMP_BOUNDARIES', 'severity': 'warning',
                                'count': self.statistics['non_midnight_dates'],
                                'message': 'Timestamps are preserved. Inclusive last-day-midnight amount criteria can exclude records that next-day-exclusive count criteria include.'})
        unknown_countries = {key: count for key, count in self.statistics['country_counts'].items()
                             if key not in ('denmark', 'sweden', 'norway')}
        if unknown_countries:
            self.issues.append({'code': 'NORDICS_UNRECOGNIZED_COUNTRIES', 'severity': 'warning',
                                'values': unknown_countries,
                                'message': 'Country comparisons preserve whitespace and ignore case. These records enter eligible aggregate results but no named-country report.'})
        known_statuses = {'', 'refund_c', 'refund_a', 'csr', 'reversed payment', 'interests',
                          'fees', 'recoveries', 'internal transfer', 'insurance premium', 'correction'}
        unknown_statuses = {key: count for key, count in self.statistics['status_counts'].items()
                            if key not in known_statuses}
        if unknown_statuses:
            self.issues.append({'code': 'NORDICS_UNRECOGNIZED_STATUSES', 'severity': 'warning',
                                'values': unknown_statuses,
                                'message': 'Unrecognized nonblank statuses affect processed counts but do not enter any reported processed amount category.'})

    @staticmethod
    def range_info(ref):
        if not isinstance(ref, _Range) or ref.sheet != 'Base':
            raise ValueError('An audited aggregate must use a Base range')
        c1, r1, c2, r2 = range_boundaries(ref.address)
        if c1 != c2 or get_column_letter(c1) not in FIELDS:
            raise ValueError('Unsupported Nordics Base aggregate column: ' + ref.address)
        if r1 is None and r2 is None:
            scope = 'all'
        elif (r1, r2) == FIXED_ROWS:
            scope = 'fixed'
        else:
            raise ValueError('Unrecognized bounded range in frozen Nordics rules: ' + ref.address)
        return get_column_letter(c1), scope

    def aggregate(self, kind, arguments):
        if kind in ('SUMBASE', 'COUNTBASE'):
            column, scope = self.range_info(arguments[0])
            if kind == 'SUMBASE' and column not in ('B', 'G'):
                raise ValueError('Unsupported direct Base sum column')
            measure = column if kind == 'SUMBASE' else 'numeric_count:' + column
            filters = []
        else:
            measure, scope = 'count', None
            if kind == 'SUMIFS':
                measure, scope = self.range_info(arguments[0])
                if measure not in ('B', 'G'):
                    raise ValueError('Unsupported conditional sum column')
                pairs = arguments[1:]
            else:
                pairs = arguments
            if not pairs or len(pairs) % 2:
                raise ValueError('Unpaired conditional aggregate arguments')
            filters = []
            for i in range(0, len(pairs), 2):
                field, pair_scope = self.range_info(pairs[i])
                if scope is not None and scope != pair_scope:
                    return _Error('#VALUE!', 'Different-sized SUMIFS/COUNTIFS source ranges')
                scope = pair_scope
                op, expected = _criterion(pairs[i + 1])
                filters.append((field, op, expected))
        key = (scope, measure, tuple(filters))
        if key in self.answers:
            return self.answers[key]
        numeric_fields = {field for field, op, value in filters if field in ('B', 'C', 'G')}
        if len(numeric_fields) > 1:
            raise ValueError('Combined amount/date predicates are outside the audited Nordics subset')
        numeric_field = next(iter(numeric_fields), None)
        numeric_criteria = [(op, value) for field, op, value in filters if field == numeric_field]
        total = ZERO
        for (inside, country, status), bucket in self.buckets.items():
            if scope == 'fixed' and not inside:
                continue
            if not all(_compare(country if field == 'F' else status, op, value)
                       for field, op, value in filters if field in ('E', 'F')):
                continue
            if numeric_field == 'C':
                total += bucket.date_index.query(numeric_criteria, measure)
            elif numeric_field in ('B', 'G'):
                if status != '':
                    raise ValueError('Amount predicates outside blank-status population are not in the audited Nordics rules')
                total += bucket.amount_indexes[numeric_field].query(numeric_criteria, measure)
            elif measure.startswith('numeric_count:'):
                total += bucket.numeric_counts[measure.split(':', 1)[1]]
            elif measure == 'count':
                total += bucket.count
            else:
                total += bucket.sums[measure]
        self.answers[key] = total
        return total


class _Evaluator:
    def __init__(self, spec, parameters, base, manual_inputs, fx_rates):
        self.spec, self.parameters, self.base = spec, parameters, base
        self.manual, self.fx_rates = manual_inputs, fx_rates
        self.memo, self.stack = {}, set()

    def cell(self, sheet, address):
        address = address.replace('$', '')
        key = sheet, address
        if key in self.memo:
            return self.memo[key]
        if key in self.stack:
            return _Error('#REF!', 'Circular reference')
        if sheet not in self.spec['sheets']:
            return _Error('#REF!', 'Unsupported sheet reference: ' + sheet)
        self.stack.add(key)
        try:
            item = self.spec['sheets'][sheet]['cells'].get(address)
            if item is None:
                value = None
            elif item.get('input') == 'manual':
                name = sheet + '!' + address
                value = self.manual.get(name)
                if value is None:
                    value = _Missing((name,))
            elif item.get('input') == 'reporting_date':
                value = Decimal(str(to_excel(self.parameters['reporting_date'])))
            elif item.get('input') == 'country':
                value = self.parameters['country']
            elif item.get('input') == 'fx_rate':
                expected_date = datetime.fromisoformat(item['lookup_date']).date()
                if expected_date == self.parameters['reporting_date'].date():
                    value = self.fx_rates.get(item['currency'])
                else:
                    value = None
                if value is None:
                    value = _Missing((f'fx_rates.{item["currency"]}@{expected_date.isoformat()}',))
            elif 'source_formula' in item:
                value = self.evaluate(_parse(item['source_formula']), sheet)
            else:
                value = item.get('source_literal')
                if item['source_type'] == 'd' and value is not None:
                    value = Decimal(str(to_excel(datetime.fromisoformat(value))))
                elif isinstance(value, (int, float)) and not isinstance(value, bool):
                    value = Decimal(str(value))
            self.memo[key] = value
            return value
        finally:
            self.stack.remove(key)

    def reference(self, raw, current_sheet):
        if '!' in raw:
            sheet, address = raw.rsplit('!', 1)
            sheet = sheet.strip("'").replace("''", "'")
        else:
            sheet, address = current_sheet, raw
        address = address.replace('$', '')
        if ':' in address:
            return _Range(sheet, address)
        if sheet == 'Base':
            return _Error('#REF!', 'Single Base-cell references are not in the audited rules')
        if not re.fullmatch(r'[A-Z]+[0-9]+', address):
            return _Error('#NAME?', 'Unsupported named reference: ' + address)
        return self.cell(sheet, address)

    def range_values(self, value):
        if not isinstance(value, _Range):
            return [value]
        if value.sheet == 'Base':
            raise ValueError('Base ranges are evaluated by indexed aggregate functions')
        c1, r1, c2, r2 = range_boundaries(value.address)
        if r1 is None or r2 is None or (c2-c1+1)*(r2-r1+1) > 10000:
            raise ValueError('Unsupported helper range')
        return [self.cell(value.sheet, f'{get_column_letter(c)}{r}')
                for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]

    def evaluate(self, node, sheet):
        kind = node[0]
        if kind == 'literal':
            return node[1]
        if kind == 'reference':
            return self.reference(node[1], sheet)
        if kind == 'unary':
            value = _number(self.evaluate(node[2], sheet))
            return value if isinstance(value, (_Missing, _Error)) or node[1] == '+' else -value
        if kind == 'binary':
            left, right = self.evaluate(node[2], sheet), self.evaluate(node[3], sheet)
            issue = _problem([left, right])
            if issue:
                return issue
            op = node[1]
            if op == '&':
                return _text(left) + _text(right)
            if op in ('=', '<>', '<', '<=', '>', '>='):
                if isinstance(left, str) and isinstance(right, str):
                    return _compare(left, op, right.casefold())
                return _compare(_number(left), op, _number(right))
            left, right = _number(left), _number(right)
            issue = _problem([left, right])
            if issue:
                return issue
            if op == '+': return left + right
            if op == '-': return left - right
            if op == '*': return left * right
            if op == '/': return left / right if right else _Error('#DIV/0!')
            raise ValueError(op)
        name, args = node[1], node[2]
        # IF and IFERROR are lazy; an irrelevant branch must not request FX or
        # turn an explicit guard into a divide-by-zero result.
        if name == 'IF':
            condition = self.evaluate(args[0], sheet)
            if isinstance(condition, (_Missing, _Error)):
                return condition
            return self.evaluate(args[1], sheet) if condition else self.evaluate(args[2], sheet) if len(args) > 2 else False
        if name == 'IFERROR':
            value = self.evaluate(args[0], sheet)
            return self.evaluate(args[1], sheet) if isinstance(value, _Error) else value
        values = [self.evaluate(arg, sheet) for arg in args]
        issue = _problem(values)
        if issue:
            return issue
        if name in ('SUMIFS', 'COUNTIFS', 'COUNTIF'):
            return self.base.aggregate(name, values)
        if name in ('SUM', 'COUNT'):
            flattened = []
            for value in values:
                if isinstance(value, _Range) and value.sheet == 'Base':
                    flattened.append(self.base.aggregate(name + 'BASE', [value]))
                else:
                    flattened.extend(self.range_values(value))
            issue = _problem(flattened)
            if issue:
                return issue
            if name == 'SUM':
                return sum((v for v in flattened if isinstance(v, Decimal)), ZERO)
            # Direct Base COUNT result is already a count; helper COUNT counts
            # numeric arguments in the ordinary Excel way.
            if len(values) == 1 and isinstance(values[0], _Range) and values[0].sheet == 'Base':
                return flattened[0]
            return Decimal(sum(isinstance(v, Decimal) for v in flattened))
        if name == 'ROUND':
            value, digits = _number(values[0]), int(_number(values[1]))
            return value.quantize(Decimal(1).scaleb(-digits), rounding=ROUND_HALF_UP)
        if name == 'DATE':
            year, month, day = (int(_number(v)) for v in values)
            # Literal DATE calls in this profile contain valid dates.
            return Decimal(str(to_excel(datetime(year, month, day))))
        if name in ('EDATE', 'EOMONTH'):
            original = from_excel(float(_number(values[0])))
            index = original.year * 12 + original.month - 1 + int(_number(values[1]))
            year, month = divmod(index, 12)
            month += 1
            last = monthrange(year, month)[1]
            day = last if name == 'EOMONTH' else min(original.day, last)
            return Decimal(str(to_excel(datetime(year, month, day))))
        if name == 'XLOOKUP':
            needle = values[0]
            haystack, results = self.range_values(values[1]), self.range_values(values[2])
            if len(haystack) != len(results):
                return _Error('#VALUE!', 'XLOOKUP arrays differ in size')
            for i, candidate in enumerate(haystack):
                equal = candidate.casefold() == needle.casefold() if isinstance(candidate, str) and isinstance(needle, str) else candidate == needle
                if equal:
                    return results[i]
            return values[3] if len(values) > 3 else _Error('#N/A', 'Reporting date has no configured FX lookup row')
        raise ValueError('Unsupported Nordics function: ' + name)


def _unit(sheet, address, scale):
    prefix = sheet.split('KPI_', 1)[0]
    currency = {'': 'EUR', 'DEN_': 'DKK', 'SWE_': 'SEK', 'NOR_': 'NOK'}.get(prefix, 'EUR')
    column, row = re.fullmatch(r'([A-Z]+)([0-9]+)', address).groups()
    row = int(row)
    kpi = sheet.rsplit('KPI_', 1)[-1]
    kind = 'label'
    if kpi == '1':
        if address == 'G4': kind = 'date'
        elif column != 'A' and 10 <= row <= 14: kind = 'amount'
        elif column != 'A' and 19 <= row <= 23: kind = 'count'
        elif column != 'A' and prefix and 29 <= row <= 33:
            kind, currency = 'amount', 'EUR'
    elif kpi == '2':
        if address == 'G4' or row == 34 and column in 'CDEFGH': kind = 'date'
        elif column in 'BCDEFGH':
            if row in list(range(11, 24)) + [25, 28, 35, 38, 54] + list(range(41, 52)): kind = 'amount'
            elif row in [24, 26, 29, 52, 53, 56]: kind = 'ratio'
            elif row in [36, 39, 55]: kind = 'count'
    elif kpi == '3':
        if address in ('B1', 'C3'): kind = 'date'
        elif column == 'C' and (6 <= row <= 11 or 13 <= row <= 23): kind = 'count'
        elif column == 'D' and (6 <= row <= 11 or 13 <= row <= 23): kind = 'amount'
    out = {'kind': kind}
    if kind == 'amount':
        out.update(currency=currency, scale=scale)
        if sheet == 'NOR_KPI_1' and address == 'B29':
            out.update(currency='NOK', declared_section_currency='EUR', source_currency_conflict=True)
    return out


def calculate_nordics(path, parameters: dict, *, manual_inputs: dict | None = None,
                      fx_rates: dict | None = None):
    """Return all 12 audited KPI sheets from Base plus explicit external inputs.

    ``fx_rates`` maps SEK/DKK/NOK to EUR per local unit for reporting_date.
    It affects only local-currency KPI_3 thresholds/labels; Base's supplied EUR
    values are never reconverted. Header overrides belong in parameters under
    header_row/column_map. The fixed source row limit 16638 is preserved.
    """
    if not isinstance(parameters, dict):
        raise TypeError('parameters must be a dictionary')
    params = dict(parameters)
    if not params.get('reporting_date'):
        raise ValueError('Nordics reporting_date must be supplied explicitly')
    params['reporting_date'] = parse_date(params['reporting_date'])
    if params['reporting_date'].time() != datetime.min.time():
        raise ValueError('reporting_date must be a date at midnight')
    params.setdefault('country', 'Nordics')
    params.setdefault('currency', 'EUR')
    params.setdefault('amount_unit', 'units')
    if not isinstance(params['country'], str) or not params['country'].strip():
        raise ValueError('country must be a nonempty label')
    if params['currency'] != 'EUR':
        raise ValueError('The Nordics profile uses the explicit Amount in euro column and requires currency EUR')
    if params['amount_unit'] not in ('units', 'thousands'):
        raise ValueError('amount_unit must be units or thousands')
    spec = load_nordics_rules()
    manual_inputs = manual_inputs or {}
    unknown = set(manual_inputs) - set(spec['manual_cells'])
    if unknown:
        raise ValueError('Unknown Nordics manual inputs: ' + ', '.join(sorted(unknown)))
    manual = {key: parse_number(value) for key, value in manual_inputs.items()}
    fx_rates = fx_rates or {}
    if set(fx_rates) - {'SEK', 'DKK', 'NOK'}:
        raise ValueError('fx_rates keys must be SEK, DKK and/or NOK')
    rates = {key: parse_number(value) for key, value in fx_rates.items()}
    if any(value is not None and value <= 0 for value in rates.values()):
        raise ValueError('FX rates must be positive EUR-per-local-unit values')
    scale = 1000 if params['amount_unit'] == 'thousands' else 1
    with localcontext() as context:
        context.prec = 50
        base = _BaseIndex(path, params)
        evaluator = _Evaluator(spec, params, base, manual, rates)
        sheets, helpers, missing = {}, {}, set()
        unavailable, errors = [], []
        for sheet_name, sheet in spec['sheets'].items():
            if 'KPI_' not in sheet_name:
                continue
            cells = {}
            for address, item in sheet['cells'].items():
                value = evaluator.cell(sheet_name, address)
                unit = _unit(sheet_name, address, scale)
                out = {key: item[key] for key in ('number_format', 'source_formula', 'source_literal', 'dependencies', 'comment') if key in item}
                out['unit'] = unit
                if isinstance(value, _Missing):
                    out.update(value=None, status='unavailable', reason=value.reason, missing_inputs=list(value.inputs))
                    missing.update(value.inputs)
                    unavailable.append(sheet_name + '!' + address)
                elif isinstance(value, _Error):
                    out.update(value=None, status='undefined', reason='excel_formula_error', excel_error=value.code)
                    if value.detail: out['detail'] = value.detail
                    errors.append({'cell': sheet_name + '!' + address, 'error': value.code, 'detail': value.detail})
                    unavailable.append(sheet_name + '!' + address)
                else:
                    if unit['kind'] == 'date' and isinstance(value, Decimal):
                        exported = from_excel(float(value)).isoformat()
                    else:
                        exported = _json(value)
                    status = 'manual_input' if item.get('input') == 'manual' else 'parameter' if item.get('input') else 'computed'
                    out.update(value=exported, status=status)
                    if isinstance(value, Decimal):
                        out['exact_decimal'] = str(value)
                        if unit['kind'] == 'ratio':
                            out['percentage_value'] = _json(value * 100)
                # Header/note text in numeric sections still remains text.
                if isinstance(out.get('value'), str) and unit['kind'] not in ('date', 'label'):
                    out['unit'] = {'kind': 'label'}
                cells[address] = out
            sheets[sheet_name] = {'cells': cells, 'merged_ranges': sheet['merged_ranges'],
                                  'bounds': sheet['bounds'], 'hidden_rows': sheet.get('hidden_rows', []),
                                  'hidden_columns': sheet.get('hidden_columns', [])}
        # Only resolved helper values are exported; unused historical FX lookup
        # rows do not turn into artificial missing-input requirements.
        for (sheet_name, address), value in evaluator.memo.items():
            if 'KPI_' in sheet_name or isinstance(value, (_Missing, _Error)):
                continue
            item = spec['sheets'][sheet_name]['cells'].get(address, {})
            if isinstance(value, Decimal) and (item.get('source_type') == 'd' or
                                               is_date_format(item.get('number_format', 'General'))):
                value = from_excel(float(value)).isoformat()
            helpers.setdefault(sheet_name, {})[address] = {'value': _json(value), **{key: item[key] for key in ('source_formula', 'source_literal', 'number_format') if key in item}}
        issues = list(base.issues) + [
            {'code': 'NORDICS_FIXED_SOURCE_RANGES', 'severity': 'warning', 'cells': ['KPI_1!B14', 'DEN_KPI_1', 'SWE_KPI_1', 'NOR_KPI_1'], 'message': 'The source mixes full columns with literal Base rows 5:16638. These bounds are preserved, not automatically expanded.'},
            {'code': 'NORDICS_FEBRUARY_REFUND_USES_MARCH', 'severity': 'warning', 'cells': [p + 'KPI_2!G42' for p in ('DEN_', 'SWE_', 'NOR_')], 'message': 'The fifth rolling column uses the fourth month date helpers in its authority-refund formula. The original formula is preserved.'},
            {'code': 'NORDICS_NORWAY_EUR_SECTION_USES_NOK', 'severity': 'warning', 'cells': ['NOR_KPI_1!B29'], 'message': 'This cell is labelled within an EUR section but sums Base local-currency column G. Its numeric value is preserved and its actual unit is marked NOK.'},
            {'code': 'NORDICS_DATE_BOUNDARY_DIFFERENCES', 'severity': 'warning', 'cells': ['NOR_KPI_1!B20', 'KPI_3!C20', 'KPI_3!C21:D22', 'DEN_KPI_3!C21:D22', 'SWE_KPI_3!C21:D22', 'NOR_KPI_3!C21:D22'], 'message': 'Inclusive/exclusive year-end boundaries differ between cells; NOR_KPI_1 B20 and main KPI_3 C20 include January 1 of the following year.'},
            {'code': 'NORDICS_LOCAL_BAND_BOUNDARY_DIFFERENCES', 'severity': 'warning', 'cells': [p + 'KPI_3!C6:D10' for p in ('DEN_', 'SWE_', 'NOR_')], 'message': 'Local count bands use >=lower and <upper while amount bands use >lower and <=upper. The first count boundary overlaps the second band, and the exact 1000-EUR-equivalent count boundary is omitted.'},
            {'code': 'NORDICS_NONPOSITIVE_FIRST_BAND', 'severity': 'warning', 'message': 'The first amount-band count and sum have no positive lower bound. Eligible zero and negative amounts are retained.'},
            {'code': 'NORDICS_FIXED_CALENDAR', 'severity': 'warning', 'message': 'The audited vintage calendar ends in 2026 and stock tables explicitly show 2025 and 2026. Reporting date changes rolling periods, not these fixed source calendars.'},
            {'code': 'NORDICS_OLD_AUTHORITY_CUTOFF', 'severity': 'warning', 'cells': ['KPI_2!C14'], 'message': 'The old-vintage authority-refund criterion uses before December 1, unlike the neighboring category cutoffs.'},
            {'code': 'NORDICS_FLOW_NOTE_CONTRADICTION', 'severity': 'warning', 'message': 'The source says Excluding current period but rolling flow formulas include the reporting month.'},
        ]
        if missing:
            issues.append({'code': 'MISSING_EXPLICIT_INPUTS', 'severity': 'warning', 'inputs': sorted(missing), 'message': 'Historical/manual values and FX rates are unavailable unless explicitly supplied; dependent cells remain null.'})
        if errors:
            issues.append({'code': 'NORDICS_FORMULA_ERRORS', 'severity': 'warning', 'cells': errors})
        if scale != 1:
            issues.append({'code': 'NORDICS_AMOUNT_SCALE_LABELS_DIFFER', 'severity': 'warning', 'message': 'Raw values and band thresholds are unchanged; declared thousands scale differs from original unscaled source currency labels.'})
        return {'profile_id': spec['profile_id'], 'reference_sha256': spec['reference_sha256'],
                'sheets': sheets, 'derived_helpers': helpers, 'issues': issues,
                'source': {'file': Path(path).name, 'sheets_read': ['Base'], 'statistics': _json(base.statistics),
                           'reader': base.metadata, 'fixed_source_row_range': list(FIXED_ROWS)},
                'parameters': {key: _json(value) for key, value in params.items()},
                'external_inputs': {'manual_inputs': {key: _json(value) for key, value in manual.items()}, 'fx_rates_eur_per_local_unit': {key: _json(value) for key, value in rates.items()}, 'fx_as_of': params['reporting_date'].date().isoformat()},
                'completeness': {'status': 'partial' if unavailable else 'complete', 'unavailable_cells': unavailable,
                                 'missing_inputs': sorted(missing)}}
