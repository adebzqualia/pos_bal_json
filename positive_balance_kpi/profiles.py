"""Audited Base calculation profiles and a fail-closed formula compiler.

Bundled profiles read only Base at calculation time. ``compile_profile`` may
read formula text and labels from a full standard-layout workbook to build an
in-memory profile; it never reads saved KPI values or Base business records.
Unprovided manual metrics remain unavailable unless explicitly supplied.
"""
from __future__ import annotations

import ast
import copy
import datetime as dt
from decimal import Decimal, localcontext
import hashlib
from importlib.resources import files
import json
from pathlib import Path
import posixpath
import re
from typing import Mapping
import warnings
import zipfile
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.utils.cell import coordinate_to_tuple

from .engine import (Parameters, Resolver, Result, AggregationPlan, json_value,
                     nodes, refs, serialize_cell)
from .reader import BaseReader, parse_date

PROFILE_NAMES = ('belgium', 'france', 'spain', 'germany', 'austria')


def normalize_formula(formula):
    """Normalize insignificant spacing/$ markers without altering string literals."""
    pieces = re.split(r'''("(?:[^"]|"")*"|'(?:[^']|'')*')''', formula)
    for i in range(0, len(pieces), 2):
        pieces[i] = re.sub(r'\s+', '', pieces[i]).replace('$', '')
        # Excel's x++y is x+(+y). This identity is safe outside string literals.
        while '++' in pieces[i]:
            pieces[i] = pieces[i].replace('++', '+')
    return ''.join(pieces)


def formula_fingerprint(formulas):
    payload = {key: normalize_formula(value) for key, value in formulas.items()}
    return hashlib.sha256(json.dumps(payload, sort_keys=True, ensure_ascii=False,
                                     separators=(',', ':')).encode()).hexdigest()

REF = re.compile(r"(?:(?:'([^']+)'|([A-Za-z_][A-Za-z_0-9 ]*))!)?(\$?[A-Z]{1,3}\$?\d+)")
PARAMS = {'KPI_1!B4': 'country', 'KPI_1!B5': 'currency',
          'KPI_1!G4': 'reporting_date', 'KPI_1!A12': 'stock_year'}
FIELDS = {'B': 'amount', 'C': 'positive_date', 'E': 'decision_status'}

def args(text):
    out, start, quoted, level = [], 0, False, 0
    for i, char in enumerate(text):
        if char == '"': quoted = not quoted
        elif not quoted:
            if char == '(': level += 1
            elif char == ')': level -= 1
            elif char == ',' and level == 0:
                out.append(text[start:i].strip()); start = i + 1
    out.append(text[start:].strip())
    return out

def reference(token, sheet):
    match = REF.fullmatch(token.strip())
    if not match: raise ValueError(f'Unsupported cell reference: {token!r}')
    return {'op': 'ref', 'cell': f'{match[1] or match[2] or sheet}!{match[3].replace("$", "")}'}

def field(token):
    match = re.fullmatch(r'Base!\$?([A-Z]+):\$?\1', token)
    if not match or match[1] not in FIELDS:
        raise ValueError(f'Unsupported Base range {token!r}')
    return FIELDS[match[1]]

def literal(value): return {'op': 'literal', 'value': value}

def criterion(text, field_name, sheet):
    match = re.fullmatch(r'"([^"]*)"(?:&(.+))?', text)
    if not match: raise ValueError(f'Unsupported criterion: {text}')
    head, tail = match.groups()
    comp = re.match(r'^(<=|>=|<>|<|>|=)?(.*)$', head)
    operator, value = comp[1] or '=', comp[2]
    if tail:
        if field_name == 'positive_date' and re.fullmatch(r'\d{2}/\d{2}/', value):
            day, month, _ = value.split('/')
            value_rule = {'op': 'date', 'year': reference(tail,sheet), 'month':int(month),'day':int(day)}
        elif not value: value_rule = reference(tail,sheet)
        else: raise ValueError(f'Unsupported concatenated criterion {text}')
    elif field_name == 'positive_date':
        value_rule = literal(dt.datetime.strptime(value, '%d/%m/%Y').isoformat())
        value_rule['type'] = 'datetime'
    elif field_name == 'amount':
        value_rule = literal(value); value_rule['type'] = 'decimal'
    else: value_rule = literal(value)
    return {'field':field_name, 'operator':operator, 'bound':value_rule}

def compile_formula(formula, sheet):
    text = normalize_formula(formula)[1:]
    if text.startswith('+'):
        return compile_formula('='+text[1:], sheet)
    level, quoted, operators = 0, False, []
    for i,char in enumerate(text):
        if char == '"': quoted = not quoted
        elif not quoted:
            if char == '(': level += 1
            elif char == ')': level -= 1
            elif level == 0 and char in '+-*/' and i>0: operators.append((i,char))
    for precedence in ('+-','*/'):
        selected=[(i,op) for i,op in operators if op in precedence]
        if selected:
            i,operator=selected[-1]
            return {'op':{'+':'add','-':'subtract','*':'multiply','/':'divide'}[operator],
                    'left':compile_formula('='+text[:i],sheet), 'right':compile_formula('='+text[i+1:],sheet)}
    match = re.fullmatch(r'(SUMIFS|COUNTIFS|COUNTIF)\((.*)\)',text)
    if match:
        fn, raw = match.groups(); values=args(raw)
        measure = 'count'
        if fn == 'SUMIFS':
            if field(values.pop(0)) != 'amount': raise ValueError(formula)
            measure = 'amount'
        if len(values)%2: raise ValueError(formula)
        filters = [criterion(values[i+1],field(values[i]),sheet) for i in range(0,len(values),2)]
        return {'op':'aggregate','measure':measure,'filters':filters}
    if text.startswith('SUM(') and text.endswith(')'):
        terms=[]
        for token in args(text[4:-1]):
            if ':' in token:
                a,b=token.split(':'); a=a.replace('$',''); b=b.replace('$','')
                from openpyxl.utils.cell import range_boundaries, get_column_letter
                left,top,right,bottom=range_boundaries(a+':'+b)
                terms.extend(reference(f'{get_column_letter(col)}{row}',sheet) for row in range(top,bottom+1) for col in range(left,right+1))
            else: terms.append(reference(token,sheet))
        return {'op':'sum','args':terms}
    for fn in ('EDATE','EOMONTH'):
        if text.startswith(fn+'(') and text.endswith(')'):
            a,b=args(text[len(fn)+1:-1])
            return {'op':fn.lower(),'date':compile_formula('='+a,sheet),'months':compile_formula('='+b,sheet)}
    if '&' in text:
        left,right=text.split('&',1)
        if not (left.startswith('"') and left.endswith('"')): raise ValueError(formula)
        return {'op':'concat','args':[literal(left[1:-1]),reference(right,sheet)]}
    references=[]
    def repl(m):
        references.append(reference(m[0],sheet)); return f'r{len(references)-1}'
    expression=REF.sub(repl,text)
    tree=ast.parse(expression,mode='eval')
    def visit(n):
        if isinstance(n,ast.Name) and re.fullmatch(r'r\d+',n.id): return references[int(n.id[1:])]
        if isinstance(n,ast.Constant) and isinstance(n.value,(int,float)): return literal(n.value)
        if isinstance(n,ast.UnaryOp) and isinstance(n.op,(ast.USub,ast.UAdd)):
            return {'op':'neg' if isinstance(n.op,ast.USub) else 'pos','arg':visit(n.operand)}
        if isinstance(n,ast.BinOp) and type(n.op) in (ast.Add,ast.Sub,ast.Mult,ast.Div):
            return {'op':{ast.Add:'add',ast.Sub:'subtract',ast.Mult:'multiply',ast.Div:'divide'}[type(n.op)],'left':visit(n.left),'right':visit(n.right)}
        raise ValueError(f'Unsupported syntax in {formula!r}: {ast.dump(n)}')
    return visit(tree.body)

def unit(sheet,coord):
    match=re.fullmatch(r'([A-Z]+)(\d+)',coord); col,row=match[1],int(match[2])
    if sheet=='KPI_2' and coord in ('B20','B21'):return 'label'
    if sheet=='KPI_1' and col!='A':
        if 10<=row<=13:return 'amount'
        if 18<=row<=21:return 'count'
    if sheet=='KPI_2' and 'B'<=col<='H':
        if row in (16,18,21,36,37,40):return 'ratio'
        if row in (28,31,39):return 'count'
        if row in (11,12,13,14,15,17,20,27,30,33,34,35,38):return 'amount'
    if sheet=='KPI_3' and row>=6:
        if col=='C':return 'count'
        if col=='D':return 'amount'
    return 'label'


def _profile_issue(code, cells, message):
    return {'code': code, 'severity': 'warning', 'cells': cells, 'message': message}


def _file_sha256(path):
    digest = hashlib.sha256()
    with Path(path).open('rb') as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b''):
            digest.update(chunk)
    return digest.hexdigest()


def _sheet_metadata(path):
    """Read small worksheet metadata without loading Base or saved KPI results."""
    main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    with zipfile.ZipFile(path) as archive:
        workbook = ET.fromstring(archive.read('xl/workbook.xml'))
        relationships = ET.fromstring(archive.read('xl/_rels/workbook.xml.rels'))
        targets = {entry.attrib['Id']: entry.attrib['Target'] for entry in relationships}
        metadata = {}
        for sheet in workbook.find('{'+main+'}sheets'):
            name = sheet.attrib['name']
            if name not in {'KPI_1', 'KPI_2', 'KPI_3', 'Date calculation'}:
                continue
            target = targets[sheet.attrib['{'+rel+'}id']]
            part = target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/'+target)
            document = ET.fromstring(archive.read(part))
            metadata[name] = {
                'merged_ranges': [node.attrib['ref'] for node in document.findall('.//{'+main+'}mergeCell')],
                'hidden_rows': [int(node.attrib['r']) for node in document.findall('.//{'+main+'}row') if node.attrib.get('hidden') == '1'],
                'hidden_columns': [{'min': int(node.attrib['min']), 'max': int(node.attrib['max'])}
                                   for node in document.findall('.//{'+main+'}col') if node.attrib.get('hidden') == '1'],
                'sheet_state': sheet.attrib.get('state', 'visible'),
            }
        return metadata


def _validate_standard_layout(workbook):
    required = {'KPI_1', 'KPI_2', 'KPI_3'}
    if not required.issubset(workbook.sheetnames):
        raise ValueError('Automatic Base profile compilation requires KPI_1, KPI_2 and KPI_3; Base-only files need an audited named profile')
    extra = [name for name in workbook.sheetnames if name.startswith('KPI_') and name not in required]
    if extra:
        raise ValueError('Unsupported additional KPI layout in Base profile: '+', '.join(extra))
    expected = {
        'KPI_1': ('B4', 'B5', 'G4', 'A12', 'B10', 'B11', 'B12', 'B13', 'B18', 'B19', 'B20', 'B21'),
        'KPI_2': ('A11', 'A12', 'A17', 'C10', 'D10', 'E10', 'C26', 'H26', 'B27', 'B28'),
        'KPI_3': ('A3', 'C4', 'D4', 'B6'),
    }
    for sheet, addresses in expected.items():
        missing = [address for address in addresses if workbook[sheet][address].value is None]
        if missing:
            raise ValueError(f'Unsupported {sheet} layout: expected cells missing: {", ".join(missing)}')
    labels = [(cell.row, str(cell.value).strip().casefold()) for row in workbook['KPI_3'].iter_rows(min_col=2,max_col=2) for cell in row if cell.value is not None]
    totals = [row for row, label in labels if label.startswith('total')]
    if len(totals) != 2 or not (7 <= totals[0] <= 20 and totals[0]+2 < totals[1] <= 100):
        raise ValueError('Unsupported KPI_3 layout: expected an amount breakdown followed by a date breakdown, each with a Total row')
    return {'amount_first_row': 6, 'amount_total_row': totals[0],
            'date_first_row': totals[0]+2, 'date_total_row': totals[1]}


def compile_profile(path, profile_id='auto'):
    """Compile actual supported formulas/labels; cached KPI results are never used.

    This is also the path for unprovided Portugal/UK full workbooks. A supplied
    workbook is not considered independently validated merely because its
    formula grammar can be compiled. Unknown functions, external dependencies,
    extra KPI families and unsupported main layouts fail visibly.
    """
    path = Path(path)
    metadata = _sheet_metadata(path)
    with warnings.catch_warnings():
        warnings.filterwarnings('ignore', message=r'^Print area cannot be set to Defined name: ')
        workbook = openpyxl.load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        if 'Base' not in workbook.sheetnames:
            raise ValueError('A Base calculation profile requires a Base worksheet')
        layout = _validate_standard_layout(workbook)
        spec = {
            'schema_version': '2.0', 'profile_id': profile_id,
            'template_id': 'positive-balance-'+profile_id+'-v3',
            'reference_filename': path.name,
            'reference_sha256': _file_sha256(path),
            'required_parameters': list(PARAMS.values())+['amount_unit'],
            'manual_cells': [], 'manual_input_definitions': {},
            'base_fields': {'amount':'Amount','positive_date':'Date of positive balance','decision_status':'Decision Status'},
            'sheets': {}, 'kpi3_layout': layout,
            'reader_policy': {'text_date_policy': 'exclude',
                              'ignore_optional_only_rows': True},
            'issues': [], 'validation_status': 'not_independently_validated' if profile_id=='auto' else 'audited_reference',
        }
        for sheet in workbook:
            if sheet.title not in {'KPI_1','KPI_2','KPI_3','Date calculation'}:
                continue
            cells = {}
            for row in sheet:
                for cell in row:
                    if cell.value is None:
                        continue
                    key = f'{sheet.title}!{cell.coordinate}'
                    item = {'number_format': cell.number_format, 'unit': unit(sheet.title,cell.coordinate)}
                    if cell.data_type == 'f':
                        item['source_formula'] = cell.value
                        try:
                            item['rule'] = compile_formula(cell.value,sheet.title)
                        except Exception as exc:
                            raise ValueError(f'Unsupported formula at {key}: {cell.value!r}: {exc}') from exc
                    else:
                        value = cell.value.isoformat() if isinstance(cell.value,(dt.date,dt.datetime)) else cell.value
                        item['source_literal'] = value
                        item['rule'] = literal(value)
                        if isinstance(cell.value,dt.datetime):
                            item['rule']['type'] = 'datetime'
                        if item['unit'] in {'amount','count','ratio'}:
                            item['rule'] = {'op':'manual','cell':key}
                    if key in PARAMS:
                        item['rule'] = {'op':'parameter','name':PARAMS[key]}
                    cells[cell.coordinate] = item
            if sheet.title == 'KPI_2':
                for address in ('C20','D20','E20'):
                    if address not in cells:
                        cells[address] = {'unit':'amount','number_format':'#,##0','source_literal':None,
                                          'rule':{'op':'manual','cell':sheet.title+'!'+address},
                                          'placeholder':True}
            spec['sheets'][sheet.title] = {'cells':cells, 'bounds':[sheet.max_row,sheet.max_column], **metadata[sheet.title]}
        all_cells = {f'{sheet}!{address}':cell for sheet,data in spec['sheets'].items() for address,cell in data['cells'].items()}
        # An absent input referenced by a formula is unavailable, not zero.
        for key in sorted({ref for item in all_cells.values() for ref in refs(item['rule'])} - set(all_cells)):
            sheet, address = key.rsplit('!',1)
            if sheet not in spec['sheets']:
                raise ValueError(f'Unsupported dependency {key}: profile only supports KPI sheets and Date calculation')
            kind = unit(sheet,address)
            if kind not in {'amount','count','ratio'}:
                raise ValueError(f'Unsupported blank or missing dependency {key}')
            item = {'unit':kind,'number_format':'General','source_literal':None,
                    'rule':{'op':'manual','cell':key},'placeholder':True}
            spec['sheets'][sheet]['cells'][address] = item
            all_cells[key] = item
        for key, item in all_cells.items():
            if item['rule']['op'] != 'manual':
                continue
            spec['manual_cells'].append(key)
            spec['manual_input_definitions'][key] = {
                'unit': item['unit'],
                'reason': 'historical_or_manual_value_not_derivable_from_Base',
                'reference_literal': item.get('source_literal'),
                'reference_value_is_not_a_runtime_default': True,
            }
        spec['manual_cells'].sort()
        formulas = {key:item['source_formula'] for key,item in all_cells.items() if 'source_formula' in item}
        spec['formula_fingerprint'] = formula_fingerprint(formulas)
        spec['source_formulas'] = formulas
        if not any(list(nodes(item['rule'],'aggregate')) for item in all_cells.values()):
            raise ValueError('KPI formulas do not use Base; use direct KPI-sheet extraction')
        spec['status_categories'] = sorted({str(n['bound']['value']) for item in all_cells.values()
                                           for rule in nodes(item['rule'],'aggregate')
                                           for n in rule['filters'] if n['field']=='decision_status' and n['bound']['op']=='literal'})
        if profile_id == 'auto':
            spec['issues'].append(_profile_issue('AUTO_PROFILE_NOT_INDEPENDENTLY_VALIDATED', 'KPI_1;KPI_2;KPI_3',
                'Rules were compiled from this workbook formula text using the supported grammar. No bundled country-reference validation is claimed. Text date cells keep their Excel type and are excluded from numeric date criteria.'))
        # These findings are conditional on the actual compiled rules, never inherited from Belgium.
        c14 = formulas.get('KPI_2!C14','')
        if '"<01/12/"' in c14:
            spec['issues'].append(_profile_issue('AUTHORITY_OLD_VINTAGE_DECEMBER','KPI_2!C14','Old-vintage authority refunds use before December 1 of the prior year, overlapping the adjacent vintage.'))
        if 'KPI_2!G34' in spec['manual_cells']:
            spec['issues'].append(_profile_issue('MANUAL_REFUND_EXCEPTION','KPI_2!G34','This cell is a manual value, not a Base formula; no neighboring formula or zero is substituted.'))
        if '1900' in formulas.get('KPI_1!B10','') and '2000' in formulas.get('KPI_1!B18',''):
            spec['issues'].append(_profile_issue('OLD_AMOUNT_COUNT_START_DIFFER','KPI_1!B10;KPI_1!B18','Old-vintage amounts start in 1900 but counts start in 2000. Both source boundaries are retained.'))
        if 'Potential Refund_A' in c14:
            spec['issues'].append(_profile_issue('POTENTIAL_REFUND_STOCK_ONLY','KPI_2!C14:E14','Stock includes Refund_A and Potential Refund_A; the monthly Refund_A formulas do not include Potential Refund_A.'))
        if '" >0"' in formulas.get('KPI_3!C6','') or '">0"' in formulas.get('KPI_3!C6',''):
            if '">0"' not in formulas.get('KPI_3!D6',''):
                spec['issues'].append(_profile_issue('NONPOSITIVE_FIRST_AMOUNT_BAND','KPI_3!C6:D6','The first count requires amount > 0, while the first amount sum includes all qualifying amounts <= 1.'))
        if any('"<=28/02/"' in f for f in formulas.values()):
            spec['issues'].append(_profile_issue('FEBRUARY_28_CUTOFF','KPI_1!D12;KPI_1!D20','February source filters end on February 28, including leap years.'))
        if any('excluding current period' in str(item.get('source_literal','')).casefold() for item in all_cells.values()):
            spec['issues'].append(_profile_issue('MONTHLY_PERIOD_LABEL_CONFLICT','KPI_2','The description says Excluding current period, but the rolling formulas include the reporting month.'))
        if 'COUNTIF' in formulas.get('KPI_2!C28','') and 'COUNTIFS' in formulas.get('KPI_2!C31',''):
            spec['issues'].append(_profile_issue('COUNT_AMOUNT_PERIOD_DIFFERENCE','KPI_2!C27:H31','Monthly counts use exclusive following boundaries while amounts use inclusive last-day midnight. A midmonth reporting date also makes the current count and amount windows differ.'))
        if '2000' in formulas.get('KPI_1!B18','') and '<01/01/' in formulas.get('KPI_2!C13',''):
            spec['issues'].append(_profile_issue('OLD_STOCK_POPULATION_DIFFERENCE','KPI_1!B10;KPI_1!B18;KPI_2!C13:C15','Old stock has an explicit lower date boundary, while old processed amount formulas have none.'))
        if any(list(nodes(item['rule'],'aggregate')) for item in spec['sheets']['KPI_3']['cells'].values()):
            spec['issues'].append(_profile_issue('FIXED_HISTORY_YEARS','KPI_3','The date-breakdown years are fixed source labels; they do not automatically roll with the reporting date or stock year.'))
        spec['issues'].extend([
            _profile_issue('INCLUSIVE_MIDNIGHT_BOUNDARIES','KPI_1;KPI_2;KPI_3','Source <=last-day date criteria end at midnight. Later timestamps are not silently included.'),
            _profile_issue('NO_AS_OF_FILTER','KPI_1;KPI_2;KPI_3','Reporting date is not a global as-of filter; each source formula retains its own date predicates.'),
        ])
        if all(not item.get('source_formula') for address,item in spec['sheets']['KPI_3']['cells'].items() if item['unit'] in {'amount','count'}):
            spec['issues'].append(_profile_issue('KPI3_MANUAL_SHEET','KPI_3','KPI_3 numeric values are manually populated and are not derivable from Base. They require explicit values or separately attributed direct extraction.'))
        return spec
    finally:
        workbook.close()


def load_profile(name):
    if name not in PROFILE_NAMES:
        raise ValueError(f'Unknown audited Base profile {name!r}; choose {", ".join(PROFILE_NAMES)} or auto for a full workbook')
    resource = files('positive_balance_kpi').joinpath('data','profiles',name+'.json')
    return json.loads(resource.read_text(encoding='utf-8'))


def matching_profiles(formulas):
    """Return audited profiles whose complete normalized formula map matches."""
    digest = formula_fingerprint(formulas)
    return [name for name in PROFILE_NAMES if load_profile(name)['formula_fingerprint'] == digest]


def compare_profile_formulas(profile, formulas):
    spec = load_profile(profile) if isinstance(profile,str) else profile
    expected = spec['source_formulas']
    differences = []
    for key in sorted(set(expected)|set(formulas)):
        a, b = expected.get(key), formulas.get(key)
        if a is None or b is None or normalize_formula(a) != normalize_formula(b):
            differences.append({'cell':key,'expected_formula':a,'actual_formula':b})
    return {'matches':not differences,'expected_fingerprint':spec['formula_fingerprint'],
            'actual_fingerprint':formula_fingerprint(formulas),'differences':differences}


def _parameters(values):
    if isinstance(values,Parameters):
        return values
    required = ('reporting_date','currency','country','stock_year','amount_unit')
    missing = [name for name in required if values.get(name) is None]
    if missing:
        raise ValueError('Base calculation requires explicit parameters: '+', '.join(missing))
    return Parameters(parse_date(values['reporting_date']), values['currency'],values['country'],
                      values['stock_year'],values['amount_unit'])


def calculate_profile(path, parameters, *, profile, manual_inputs=None, header_row=None, column_map=None):
    """Compute serialized cells solely from Base using a named or compiled spec.

    ``profile='auto'`` additionally reads KPI/support formula text and labels to
    obtain rules. Formula caches are never calculation inputs in this mode.
    """
    spec = compile_profile(path) if profile == 'auto' else load_profile(profile) if isinstance(profile,str) else copy.deepcopy(profile)
    params = _parameters(parameters)
    with localcontext() as context:
        context.prec = 50
        resolver = Resolver(spec,params,manual_inputs)
        plan = AggregationPlan(resolver)
        with BaseReader(path,header_row=header_row,column_map=column_map,strict=True,**spec.get('reader_policy',{})) as reader:
            for record in reader:
                plan.add(record)
            metadata = dict(reader.metadata)
            issues = copy.deepcopy(spec.get('issues',[])) + copy.deepcopy(reader.issues)
        plan.finish()
        resolver.plan = plan
        text_count = metadata.get('text_positive_dates',0)
        if text_count:
            plan.statistics['blank_positive_dates'] -= text_count
            plan.statistics['text_positive_dates'] = text_count
        sheets = {}
        unavailable = []
        for sheet,data in spec['sheets'].items():
            cells = {}
            for address,item in data['cells'].items():
                key = sheet+'!'+address
                result = resolver.cell(key)
                cells[address] = serialize_cell(key,item,result,resolver)
                if item.get('placeholder'):
                    cells[address]['placeholder'] = True
                if not result.available and sheet.startswith('KPI_'):
                    unavailable.append(key)
            sheets[sheet] = {key:copy.deepcopy(value) for key,value in data.items() if key != 'cells'}
            sheets[sheet]['cells'] = cells
        missing = [key for key in spec['manual_cells'] if resolver.manual.get(key) is None]
        for key in missing:
            issues.append(_profile_issue('MISSING_MANUAL_INPUT',key,'No explicit historical/manual value was supplied; the value and dependent calculations remain unavailable.'))
        undefined = [sheet+'!'+address for sheet,data in sheets.items() for address,cell in data['cells'].items() if cell.get('reason')=='division_by_zero']
        if undefined:
            issues.append(_profile_issue('ZERO_DENOMINATORS',undefined,'Undefined source ratios are null, never zero or non-standard JSON NaN/Infinity.'))
        layout = spec['kpi3_layout']
        for column,kind in (('C','counts'),('D','amounts')):
            first = sheets['KPI_3']['cells'].get(f'{column}{layout["amount_total_row"]}',{}).get('value')
            second = sheets['KPI_3']['cells'].get(f'{column}{layout["date_total_row"]}',{}).get('value')
            if isinstance(first,(int,float)) and isinstance(second,(int,float)) and abs(first-second)>1e-7:
                issues.append(_profile_issue('KPI3_TOTALS_DIFFER',f'KPI_3!{column}{layout["amount_total_row"]};KPI_3!{column}{layout["date_total_row"]}',f'Amount-band and date-breakdown {kind} differ under the actual source populations. No balancing adjustment was made.'))
        if plan.statistics['unknown_status_records']:
            issue = _profile_issue('UNKNOWN_DECISION_STATUSES','Base!Decision Status','Some status values are not named by this profile; numeric and amount formula populations can differ.')
            issue.update(count=plan.statistics['unknown_status_records'],examples=plan.statistics['unknown_status_examples'])
            issues.append(issue)
        if params.currency != 'EUR' or params.amount_unit != 'units':
            issues.append(_profile_issue('SOURCE_CURRENCY_LABELS_DIFFER','KPI_1;KPI_2;KPI_3','Original source labels are retained. Declared currency/scale describe raw values; no currency conversion or rescaling is performed.'))
        return {
            'profile_id':spec['profile_id'],'template_id':spec['template_id'],
            'reference_sha256':spec['reference_sha256'],'formula_fingerprint':spec['formula_fingerprint'],
            'validation_status':spec['validation_status'],
            'sheets':sheets,'issues':issues,'parameters':params.as_dict(),
            'source':{'statistics':{key:json_value(value) for key,value in plan.statistics.items()},
                      'reader':metadata,'sheets_read':['Base'],
                      'formula_sheets_read':list(spec['sheets']) if spec['profile_id']=='auto' else [],
                      'rule_source':'input_workbook_formula_text' if spec['profile_id']=='auto' else 'bundled_audited_profile',
                      'cached_kpi_values_used':False},
            'manual_cells':spec['manual_cells'],'manual_input_definitions':spec['manual_input_definitions'],
            'completeness':{'status':'partial' if unavailable else 'complete','missing_manual_inputs':missing,'unavailable_cells':unavailable},
        }
