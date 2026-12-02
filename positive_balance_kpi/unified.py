"""One presentation schema for calculated Base results and reported KPI cells.

This module never aggregates customer records and never recalculates a reported
KPI value. It assigns common table/measure identifiers while retaining original
labels, source addresses, units, additional tables and every source cell.
"""
from __future__ import annotations

from copy import deepcopy
from datetime import date, datetime
from decimal import Decimal
import re

from .reader import parse_number


SECTION_NAMES = {
    'KPI_1': ('stock_amount', 'stock_contract_count'),
    'KPI_2': ('efficiency_by_vintage', 'efficiency_by_month'),
    'KPI_3': ('balances_by_amount', 'balances_by_positive_balance_date'),
}
KPI_NAMES = {'KPI_1': 'Stock', 'KPI_2': 'Processing efficiency', 'KPI_3': 'Positive balance breakdowns'}
UNAVAILABLE = {'unavailable', 'undefined', 'error'}
PLACEHOLDERS = {'', '-', '–', '—', 'n/a', 'na', 'n.a.', '#n/a'}


def _json(value):
    if isinstance(value, Decimal):
        return int(value) if value == value.to_integral_value() else float(value)
    if isinstance(value, (date, datetime)):
        return value.isoformat()
    return value


def _text(value):
    return re.sub(r'\s+', ' ', str(value or '')).strip()


def _slug(value):
    text = _text(value).lower()
    for symbol, word in (('<=', ' le '), ('>=', ' ge '), ('<', ' lt '), ('>', ' gt '),
                         ('≤', ' le '), ('≥', ' ge ')):
        text = text.replace(symbol, word)
    return re.sub(r'[^a-z0-9]+', '_', text).strip('_') or 'unlabelled'


def _value(sheet, address):
    return sheet.get('cells', {}).get(address, {}).get('value')


def _rownum(address):
    match = re.fullmatch(r'[A-Z]+(\d+)', address)
    return int(match[1]) if match else -1


def _colnum(column):
    n = 0
    for c in column:
        n = n * 26 + ord(c) - 64
    return n


def _column(n):
    out = ''
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def _unit(kind, currency, scale):
    if kind == 'amount':
        return {'kind': kind, 'currency': currency, 'scale': scale}
    if kind == 'count':
        return {'kind': kind, 'basis': 'See source formula or original reported definition.'}
    if kind == 'ratio':
        return {'kind': kind, 'scale': 1, 'percentage_multiplier': 100}
    return {'kind': kind}


def _metric(sheet_name, sheet, address, kind, currency, scale, *, merged=False):
    raw = sheet.get('cells', {}).get(address)
    out = {'value': None, 'status': 'not_reported', 'unit': _unit(kind, currency, scale),
           'source_address': f'{sheet_name}!{address}'}
    if raw is None:
        out['reason'] = 'blank_or_merged_source_position'
        return out
    # Keep errors and missing cached results distinct from a genuinely blank cell.
    out.update(deepcopy(raw))
    out['unit'] = _unit(kind, currency, scale)
    actual_unit = raw.get('unit')
    if isinstance(actual_unit, dict) and actual_unit.get('kind') == kind:
        # An audited formula can contradict its section's currency label
        # (NOR_KPI_1 B29 sums NOK in a section labelled EUR). Keep that fact.
        if kind == 'amount' and actual_unit.get('currency'):
            if actual_unit.get('currency') != currency:
                out['declared_section_unit'] = _unit(kind, currency, scale)
            out['unit'] = deepcopy(actual_unit)
        elif kind != 'amount':
            out['unit'] = deepcopy(actual_unit)
    out['source_address'] = f'{sheet_name}!{address}'
    out['value'] = _json(raw.get('value'))
    if merged:
        out['merged_span_value'] = True
    if out.get('status') in UNAVAILABLE:
        return out
    value = out['value']
    if isinstance(value, str):
        if value.strip().casefold() in PLACEHOLDERS:
            out.update(value=None, status='not_reported', original_text=value,
                       reason='source_text_placeholder')
            return out
        try:
            percent_text = kind == 'ratio' and value.strip().endswith('%')
            parsed = parse_number(value.strip()[:-1].strip() if percent_text else value)
            if percent_text and parsed is not None:
                parsed /= 100
        except (ValueError, TypeError):
            out.update(value=None, status='not_reported', original_text=value,
                       reason='source_position_contains_text')
            return out
        if parsed is not None:
            out['value'] = _json(parsed)
            out['exact_decimal'] = str(parsed)
            out['original_text'] = value
            out['normalization'] = 'French/standard numeric text parsed explicitly'
    elif value is None:
        out.update(status='not_reported', reason='empty_reported_value')
    if isinstance(out['value'], bool):
        out.update(value=None, status='error', reason='boolean_in_numeric_measure')
    if kind == 'ratio' and isinstance(out['value'], (int, float)):
        out['percentage_value'] = _json(Decimal(str(out['value'])) * 100)
    return out


def _empty_section(section_id, reason='section_not_present_in_source'):
    return {'id': section_id, 'title': None, 'status': 'not_reported', 'reason': reason,
            'columns': [], 'rows': [], 'notes': []}


def _section_status(section):
    measures = [m for row in section.get('rows', []) for m in row.get('values', {}).values()]
    if not measures or all(m.get('status') == 'not_reported' for m in measures):
        return 'not_reported'
    if any(m.get('status') in UNAVAILABLE for m in measures):
        return 'partial'
    return 'available'


def _notes(sheet_name, sheet, addresses):
    return [{'text': _json(_value(sheet, a)), 'source_address': f'{sheet_name}!{a}'}
            for a in addresses if _value(sheet, a) is not None]


def _bounds_from_aggregates(cell):
    # A formula can contain different windows. Keep every original predicate.
    return deepcopy(cell.get('aggregations', []))


def _stock_sections(sheet_name, sheet, currency, scale):
    sections, extra = {}, []
    headers = sorted(_rownum(a) for a, c in sheet.get('cells', {}).items()
                     if re.fullmatch(r'A\d+', a) and _text(c.get('value')).casefold() == 'vintage')
    for index, header in enumerate(headers):
        title_row = max((r for r in range(1, header) if
                         'evolution of stock' in _text(_value(sheet, f'A{r}')).lower()), default=header - 2)
        title = _value(sheet, f'A{title_row}')
        count = 'number' in _text(title).lower() or index == 1
        kind = 'count' if count else 'amount'
        section_id = 'stock_contract_count' if count else ('stock_amount' if index == 0 else 'stock_amount_eur')
        section_currency = 'EUR' if index >= 2 and 'eur' in _text(title).lower() else currency
        columns = [{'id': 'total', 'label': _value(sheet, f'B{header}'), 'kind': 'total',
                    'source_address': f'{sheet_name}!B{header}'}]
        for month, col in enumerate('CDEFGHIJKLMN', 1):
            columns.append({'id': f'month_{month:02}', 'label': _value(sheet, f'{col}{header}'),
                            'kind': 'month', 'month': month,
                            'source_address': f'{sheet_name}!{col}{header}'})
        rows = []
        for r in range(header + 1, header + 20):
            label = _value(sheet, f'A{r}')
            if label is None:
                break
            total = 'total' in _text(label).casefold()
            if not total and not isinstance(label, (int, float)) and not _text(label).startswith('<'):
                break
            values = {}
            for col, definition in zip('BCDEFGHIJKLMN', columns):
                addr = f'{col}{r}'
                merged = any(span.startswith(addr + ':') for span in sheet.get('merged_ranges', []))
                values[definition['id']] = _metric(sheet_name, sheet, addr, kind, section_currency, scale, merged=merged)
            rows.append({'id': 'total' if total else 'vintage_' + _slug(label), 'label': label,
                         'kind': 'total' if total else 'detail',
                         'period': {'kind': 'reported_vintage', 'label': label,
                                    'year': int(label) if isinstance(label, (int, float)) else None},
                         'source_address': f'{sheet_name}!A{r}', 'values': values})
            if total:
                break
        section = {'id': section_id, 'title': title, 'source_sheet': sheet_name,
                   'columns': columns, 'rows': rows,
                   'notes': _notes(sheet_name, sheet, [f'D{title_row}']),
                   'unit': _unit(kind, section_currency, scale)}
        section['status'] = _section_status(section)
        if section_id in SECTION_NAMES['KPI_1']:
            sections[section_id] = section
        else:
            extra.append(section)
    return sections, extra


def _efficiency_row(label, row, header, monthly):
    s = _text(label).lower()
    if s.startswith('breakdown'):
        return 'processed_breakdown_heading', 'heading'
    if 'reminder stock' in s:
        return 'previous_remaining_amount', 'amount'
    if 'stock processed during' in s:
        return 'period_processing_rate', 'ratio'
    if 'total amount of credit' in s:
        return 'stock_amount', 'amount'
    if 'monthly flow' in s:
        return ('new_count', 'count') if 'nbr' in s or 'number' in s else ('new_amount', 'amount')
    if s.startswith('contracts processed'):
        return ('processed_count', 'count') if 'nbr' in s or 'number' in s else ('processed_amount', 'amount')
    if s.startswith('with client refund'):
        return 'processed_category_1_amount', 'amount'
    if s.startswith('with public authorities') or 'customer not reachable' in s:
        return 'processed_category_2_amount', 'amount'
    if s.startswith('without refund') or s.startswith('false positive'):
        return 'processed_category_3_amount', 'amount'
    if s.startswith('efficiency'):
        return ('processing_count_rate', 'ratio') if 'nbr' in s or 'number' in s else ('processing_amount_rate', 'ratio')
    if 'expected amount to be processed' in s or 'new expected credit balance' in s:
        return 'remaining_amount', 'amount'
    if s.startswith('in number of contract'):
        return 'remaining_count', 'count'
    if '% of stock to be processed' in s:
        return 'remaining_rate', 'ratio'
    if s.startswith('with '):
        return 'additional_' + _slug(s[5:].rstrip(':')) + '_amount', 'amount'
    return 'source_row_' + str(row), 'amount'


def _efficiency_sections(sheet_name, sheet, currency, scale):
    cells = sheet.get('cells', {})
    flow_title = next((_rownum(a) for a, c in cells.items() if re.fullmatch(r'A\d+', a)
                       and 'efficiency on flows' in _text(c.get('value')).lower()), None)
    sections = {}
    for section_id, title_row, header, end, monthly in (
        ('efficiency_by_vintage', 7, 10, (flow_title or 23) - 2, False),
        ('efficiency_by_month', flow_title or 23, (flow_title or 23) + 3,
         max((_rownum(a) for a in cells if re.fullmatch(r'A\d+', a)), default=40), True),
    ):
        if monthly and flow_title is None:
            continue
        columns, source_cols = [], []
        for n in range(2, 9 if monthly else 12):
            col = _column(n)
            label = _value(sheet, f'{col}{header}')
            if label is None:
                if n == 2:
                    label = 'Total'
                else:
                    break
            key = 'total' if n == 2 else ('month_' + str(n - 3) if monthly else 'vintage_' + _slug(label))
            period = {'kind': 'reported_month', 'label': label} if monthly and n > 2 else {'kind': 'reported_vintage', 'label': label}
            if monthly and isinstance(label, str) and re.match(r'^\d{4}-\d{2}-\d{2}', label):
                period['month'] = label[:7]
                period['reported_date'] = label
                key = label[:7]
            columns.append({'id': key, 'label': label, 'kind': 'total' if n == 2 else 'period',
                            'period': period, 'source_address': f'{sheet_name}!{col}{header}'})
            source_cols.append(col)
        rows = []
        for r in range(header + 1, end + 1):
            label_col = 'A' if _value(sheet, f'A{r}') is not None else 'B'
            label = _value(sheet, f'{label_col}{r}')
            if not isinstance(label, str) or not label.strip():
                continue
            # Ignore later unrelated notes and never interpret a note as a measure.
            s = _text(label).lower()
            if not any(token in s for token in ('credit balance', 'contracts processed', 'with ', 'without ',
                                                'false positive', 'efficiency', 'stock', 'monthly flow', 'in number', 'breakdown', 'expected amount')):
                continue
            row_id, kind = _efficiency_row(label, r, header, monthly)
            if kind == 'heading':
                rows.append({'id': row_id, 'label': label, 'kind': 'heading', 'values': {},
                             'source_address': f'{sheet_name}!{label_col}{r}'})
                continue
            values = {column['id']: _metric(sheet_name, sheet, f'{col}{r}', kind, currency, scale)
                      for col, column in zip(source_cols, columns)}
            rows.append({'id': row_id, 'label': label, 'kind': 'detail', 'values': values,
                         'source_address': f'{sheet_name}!{label_col}{r}'})
        section = {'id': section_id, 'title': _value(sheet, f'A{title_row}'), 'source_sheet': sheet_name,
                   'columns': columns, 'rows': rows,
                   'notes': _notes(sheet_name, sheet, [f'F{title_row}' if monthly else 'C7']),
                   'category_policy': 'Category 1/2/3 identify template positions. Original labels define their country-specific meaning.'}
        section['status'] = _section_status(section)
        sections[section_id] = section
    return sections


def _balance_sections(sheet_name, sheet, currency, scale):
    cells = sheet.get('cells', {})
    titles = [(r, _value(sheet, f'A{r}')) for r in sorted({_rownum(a) for a in cells if re.fullmatch(r'A\d+', a)})]
    amount_start = next((r for r, title in titles if 'step of amount' in _text(title).lower()), None)
    date_start = next((r for r, title in titles if 'date of positive balance' in _text(title).lower()), None)
    sections = {}
    for section_id, start, stop in (
        ('balances_by_amount', amount_start, date_start),
        ('balances_by_positive_balance_date', date_start, None),
    ):
        if start is None:
            continue
        rows = []
        for r in range(start, stop or start + 40):
            label = _value(sheet, f'B{r}')
            if label is None:
                continue
            total = _text(label).lower().startswith('total')
            if section_id.endswith('positive_balance_date') and not total and not isinstance(label, (int, float)) and not _text(label).startswith('<'):
                continue
            vals = {key: _metric(sheet_name, sheet, f'{col}{r}', kind, currency, scale)
                    for key, col, kind in [('count', 'C', 'count'), ('amount', 'D', 'amount')]}
            row = {'id': 'total' if total else ('vintage_' if date_start == start else 'band_') + _slug(label),
                   'label': label, 'kind': 'total' if total else 'detail', 'values': vals,
                   'source_address': f'{sheet_name}!B{r}'}
            if not total:
                row['definition'] = {'kind': 'reported_vintage' if date_start == start else 'reported_amount_band',
                                     'original_label': label,
                                     'count_aggregations': _bounds_from_aggregates(cells.get(f'C{r}', {})),
                                     'amount_aggregations': _bounds_from_aggregates(cells.get(f'D{r}', {}))}
            rows.append(row)
            if total:
                break
        section = {'id': section_id, 'title': _value(sheet, f'A{start}'), 'source_sheet': sheet_name,
                   'columns': [{'id': 'count', 'label': _value(sheet, 'C4'), 'kind': 'measure', 'unit': _unit('count', currency, scale)},
                               {'id': 'amount', 'label': _value(sheet, 'D4'), 'kind': 'measure', 'unit': _unit('amount', currency, scale)}],
                   'rows': rows, 'notes': _notes(sheet_name, sheet, ['A3', 'A25', 'B25']),
                   'population_policy': 'Use the source formulas/labels; the same table does not imply the same processing-status population in every country.'}
        section['status'] = _section_status(section)
        sections[section_id] = section
    return sections


def _table_region(sheet_name, sheet, region, title):
    # Supplementary tables retain physical rows/columns because they have no
    # equivalent common measure in other templates.
    from openpyxl.utils.cell import range_boundaries
    left, top, right, bottom = range_boundaries(region)
    rows = []
    for r in range(top, bottom + 1):
        values = { _column(c): {**deepcopy(sheet['cells'][f'{_column(c)}{r}']),
                               'source_address': f'{sheet_name}!{_column(c)}{r}'}
                   for c in range(left, right + 1) if f'{_column(c)}{r}' in sheet.get('cells', {})}
        if values:
            rows.append({'source_row': r, 'values': values})
    return {'id': _slug(title), 'title': title, 'source_sheet': sheet_name, 'source_range': region,
            'rows': rows, 'status': 'available' if rows else 'not_reported'}


def _group(sheets, prefix, parameters):
    first = sheets.get(prefix + 'KPI_1', {})
    currency = _value(first, 'B5') or parameters.get('currency')
    country = _value(first, 'B4') or parameters.get('country')
    reporting_date = _value(first, 'G4') or parameters.get('reporting_date')
    scale = 1000 if parameters.get('amount_unit') == 'thousands' else 1
    kpis, additional = {}, []
    for number in (1, 2, 3):
        kpi_id, sheet_name = f'KPI_{number}', prefix + f'KPI_{number}'
        sheet = sheets.get(sheet_name)
        sections = {}
        if sheet:
            if number == 1:
                sections, extra = _stock_sections(sheet_name, sheet, currency, scale)
                additional.extend(extra)
            elif number == 2:
                sections = _efficiency_sections(sheet_name, sheet, currency, scale)
            else:
                sections = _balance_sections(sheet_name, sheet, currency, scale)
        for section_id in SECTION_NAMES[kpi_id]:
            sections.setdefault(section_id, _empty_section(section_id))
        statuses = [s['status'] for s in sections.values()]
        status = 'not_reported' if all(s == 'not_reported' for s in statuses) else ('partial' if any(s != 'available' for s in statuses) else 'available')
        kpis[kpi_id] = {'id': kpi_id, 'name': KPI_NAMES[kpi_id], 'status': status,
                        'source_sheet': sheet_name if sheet else None, 'sections': sections}
    return {'entity': country, 'currency': currency, 'amount_scale': scale,
            'reporting_date': _json(reporting_date), 'kpis': kpis,
            'additional_sections': additional, 'source_prefix': prefix}


def _romania(sheets, parameters):
    """Map only equivalent reported distributions; do not invent KPI_1/KPI_2."""
    name = 'Quantitative follow up'
    sheet = sheets[name]
    scale = 1000 if parameters.get('amount_unit') == 'thousands' else 1
    currency = parameters.get('currency', 'EUR')
    groups = []
    for period_col, count_col, amount_col in [('C', 'C', 'D'), ('E', 'E', 'F')]:
        report = _group({}, '', parameters)
        report.update(entity=_value(sheet, 'A1') or parameters.get('country'), currency=currency,
                      reporting_date=_value(sheet, period_col + '3'), source_prefix=name + ':' + period_col)
        for sid, first, last, title_cell in [('balances_by_amount', 12, 17, 'A12'),
                                             ('balances_by_positive_balance_date', 19, 24, 'A19')]:
            rows = []
            for r in range(first, last + 1):
                label = _value(sheet, f'B{r}')
                total = r == last
                rows.append({'id': 'total' if total else ('band_' if first == 12 else 'vintage_') + _slug(label),
                             'label': label, 'kind': 'total' if total else 'detail',
                             'source_address': f'{name}!B{r}',
                             'values': {'count': _metric(name, sheet, f'{count_col}{r}', 'count', currency, scale),
                                        'amount': _metric(name, sheet, f'{amount_col}{r}', 'amount', currency, scale)}})
            sec = {'id': sid, 'title': _value(sheet, title_cell), 'source_sheet': name,
                   'columns': [{'id': 'count', 'label': _value(sheet, count_col + '4')},
                               {'id': 'amount', 'label': _value(sheet, amount_col + '4')}],
                   'rows': rows, 'notes': _notes(name, sheet, ['A26']),
                   'mapping_basis': 'Equivalent amount/date breakdown reported on the alternative Quantitative follow up sheet.',
                   'population_policy': 'Reported positive balances; processing-status filter is not specified in this workbook.'}
            sec['status'] = _section_status(sec)
            report['kpis']['KPI_3']['sections'][sid] = sec
        statuses = [s['status'] for s in report['kpis']['KPI_3']['sections'].values()]
        report['kpis']['KPI_3'].update(status='partial' if any(s != 'available' for s in statuses) else 'available', source_sheet=name)
        report['additional_sections'] = [
            _table_region(name, sheet, 'A3:F10', 'Positive balances by product, current and prior snapshot'),
            _table_region(name, sheet, 'G20:H22', 'Remaining balance from the previous year'),
            _table_region(name, sheet, 'A28:F31', 'Annual regularisation'),
        ]
        groups.append(report)
    return groups[0], groups[1:]


def normalize_report(sheets, parameters, source, issues=None):
    """Build the same six common sections for every source mode.

    All original cells survive in source_sheets. Additional country reports,
    historical snapshots and extra source tables are kept without combining
    currencies or treating overlapping populations as additive.
    """
    issues = deepcopy(issues or [])
    if 'KPI_1' not in sheets and 'Quantitative follow up' in sheets:
        main, children = _romania(sheets, parameters)
        issues.append({'code': 'ALTERNATIVE_ROMANIA_LAYOUT', 'severity': 'warning',
                       'message': 'No KPI_X sheets. Equivalent amount/date distributions are mapped to KPI_3; KPI_1 and KPI_2 remain not_reported. Product, history and regularisation tables are retained separately.'})
    else:
        main = _group(sheets, '', parameters)
        prefixes = sorted({m[1] for name in sheets if (m := re.fullmatch(r'(.+_)KPI_1', name))})
        children = [_group(sheets, prefix, parameters) for prefix in prefixes]
    if main['currency'] != 'EUR' and any(
        isinstance(cell.get('value'), str) and (' in eur' in cell['value'].lower() or '€' in cell['value'])
        for name, sheet in sheets.items() if name in ('KPI_1', 'KPI_2', 'KPI_3')
        for cell in sheet.get('cells', {}).values()
    ):
        issues.append({'code': 'SOURCE_CURRENCY_LABELS_DIFFER', 'severity': 'warning',
                       'message': f"Currency metadata declares {main['currency']} while some original labels say EUR/€. Values and labels are preserved; no exchange-rate conversion or threshold correction is inferred."})
        bands = main['kpis']['KPI_3']['sections']['balances_by_amount']['rows']
        details = [row for row in bands if row['kind'] == 'detail']
        if details and '€' in str(details[0].get('label')) and all(
            row['values']['count'].get('value') == 0 for row in details[1:]
        ) and isinstance(details[0]['values']['count'].get('value'), (int, float)) and details[0]['values']['count']['value'] > 0:
            issues.append({'code': 'AMOUNT_BAND_ALLOCATION_REQUIRES_REVIEW', 'severity': 'warning',
                           'source_address': details[0]['source_address'],
                           'message': 'The entire reported population is allocated to the first euro-labelled band while amounts are declared in another currency. Band membership cannot be verified without the underlying records and relevant conversion definition; the reported allocation is preserved.'})
    format_conflicts = [f'{name}!{address}' for name, sheet in sheets.items()
                        for address, cell in sheet.get('cells', {}).items()
                        if re.search(r'F_?t', cell.get('number_format', ''))]
    if main['currency'] == 'EUR' and format_conflicts:
        issues.append({'code': 'SOURCE_NUMBER_FORMAT_CURRENCY_CONFLICT', 'severity': 'warning',
                       'cells': format_conflicts,
                       'message': 'Some original number formats include Ft while amount headers declare EUR. Original values and formats are retained; no conversion is inferred.'})
    text_placeholders = []
    for group in [main, *children]:
        sections = group['kpis']['KPI_3']['sections']
        first = next((r for r in sections['balances_by_amount']['rows'] if r['kind'] == 'total'), None)
        second = next((r for r in sections['balances_by_positive_balance_date']['rows'] if r['kind'] == 'total'), None)
        if first and second:
            for kind in ('count', 'amount'):
                a, b = first['values'][kind].get('value'), second['values'][kind].get('value')
                if isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(Decimal(str(a)) - Decimal(str(b))) > Decimal('0.000001'):
                    issues.append({'code': 'KPI3_TOTALS_DIFFER', 'severity': 'warning',
                                   'entity': group['entity'], 'measure': kind,
                                   'amount_breakdown_total': a, 'date_breakdown_total': b,
                                   'message': 'The two source breakdown totals differ. Their distinct populations or manual values are preserved without a balancing adjustment.'})
    # Italy's source includes hidden supporting tables used by its reported KPIs.
    second = sheets.get('KPI_2', {})
    if any(re.fullmatch(r'(?:L|M|N|O|P|Q|R|S|T|U|V|W|X|Y|Z|AA|AB|AC|AD|AE|AF)(?:2[2-9]|3[0-7])', a)
           for a in second.get('cells', {})):
        main['additional_sections'].extend([
            _table_region('KPI_2', second, 'L22:AF37', 'Additional monthly processing table'),
            _table_region('KPI_2', second, 'Y16:AF19', 'Additional historical stock inputs'),
        ])
    # Keep the whole raw/calc cell map: this makes missing normalized mappings
    # reviewable and preserves notes, descriptions, hidden cells and extra KPIs.
    raw_sheets = deepcopy(sheets)
    incomplete = []
    for name, sheet in raw_sheets.items():
        for addr, cell in sheet.get('cells', {}).items():
            cell['value'] = _json(cell.get('value'))
            if cell.get('status') in UNAVAILABLE:
                incomplete.append(f'{name}!{addr}')
    # Normalization can itself discover an invalid numeric value (for example,
    # an Excel boolean in an amount slot). Its error must reach report quality.
    for group in [main, *children]:
        sections = [section for kpi in group['kpis'].values() for section in kpi['sections'].values()]
        sections.extend(group.get('additional_sections', []))
        for section in sections:
            for row in section.get('rows', []):
                for metric in row.get('values', {}).values():
                    address = metric.get('source_address')
                    if metric.get('status') in UNAVAILABLE and address and address not in incomplete:
                        incomplete.append(address)
                    if metric.get('reason') == 'source_text_placeholder' and address and address not in text_placeholders:
                        text_placeholders.append(address)
    if text_placeholders:
        issues.append({'code': 'REPORTED_TEXT_PLACEHOLDERS', 'severity': 'warning', 'cells': text_placeholders,
                       'message': 'Numeric positions contain text placeholders. Their original text is retained and normalized values are not_reported, never assumed zero.'})
    missing_sections = [f'{kid}.{sid}' for kid, kpi in main['kpis'].items()
                        for sid, sec in kpi['sections'].items() if sec['status'] == 'not_reported']
    report = {'schema_version': '3.0', 'input_file': source.get('file'),
              'entity': main.pop('entity'), 'reporting_date': main.pop('reporting_date'),
              'currency': main.pop('currency'), 'amount_scale': main.pop('amount_scale'),
              'parameters': deepcopy(parameters), 'source': deepcopy(source),
              'kpis': main['kpis'], 'additional_sections': main['additional_sections'],
              'additional_reports': children, 'source_sheets': raw_sheets,
              'quality': {'status': 'partial' if incomplete or missing_sections else 'complete',
                          'unavailable_cells': incomplete, 'not_reported_sections': missing_sections,
                          'issues': issues},
              'comparability': 'Common JSON structure preserves each source definition. Do not combine reports, statuses, periods, currencies or nested country totals without checking their definitions.'}
    return report
