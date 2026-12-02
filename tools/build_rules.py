"""Development compiler: freeze the reference's labels and rules, never its caches.

Runtime does not import this module or need the reference workbook. The supported
grammar is deliberately limited; an unrecognized expression fails compilation.
"""
from __future__ import annotations
import argparse
import ast
import datetime as dt
import hashlib
import json
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
import openpyxl

REF = re.compile(r"(?:(?:'([^']+)'|([A-Za-z_][A-Za-z_0-9 ]*))!)?(\$?[A-Z]{1,3}\$?\d+)")
PARAMS = {'KPI_1!B4': 'country', 'KPI_1!B5': 'currency',
          'KPI_1!G4': 'reporting_date', 'KPI_1!A12': 'stock_year'}
MANUAL = ['KPI_2!C20', 'KPI_2!D20', 'KPI_2!E20', 'KPI_2!G34']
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
    text = formula[1:]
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

def build(path):
    w=openpyxl.load_workbook(path,read_only=True,data_only=False)
    spec={'schema_version':'1.0','template_id':'positive-balance-reference-v2',
          'reference_sha256':hashlib.sha256(Path(path).read_bytes()).hexdigest(),
          'reference_filename':Path(path).name,
          'required_parameters':list(PARAMS.values())+['amount_unit'],
          'manual_cells':MANUAL,'fixed_history_years':list(range(2018,2027)),
          'base_fields':{'amount':'Amount','positive_date':'Date of positive balance','decision_status':'Decision Status'},
          'base_columns':{'A':'Contract number','B':'Amount','C':'Date of positive balance','D':'Date of decision',
                          'E':'Decision Status','F':'Operation system','G':'Product','H':'File processed',
                          'I':'Amount of decision & comments','J':'Credit balance closed'},
          'source_notes':{'KPI_1!A12':'Current Year','Base!E4':'Refund_C: Client refund; Refund_A: Public Authority refund; No Refund',
                          'Base!H4':'Y: Yes; N: No','Base!J4':'Y: Yes; N: No'},
          'status_categories':['Refund_C','Refund_A','No refund'],
          'kpi_3_decision_statuses':['','Refund_A'],
          'defined_names':{key:n.attr_text for key,n in w.defined_names.items()},'sheets':{}}
    z=zipfile.ZipFile(path); ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    for index,s in enumerate(w,1):
        if s.title=='Base':continue
        cells={}
        for row in s:
            for cell in row:
                if cell.value is None:continue
                key=f'{s.title}!{cell.coordinate}'
                item={'number_format':cell.number_format,'unit':unit(s.title,cell.coordinate)}
                if cell.data_type=='f':
                    item['source_formula']=cell.value
                    item['rule']=compile_formula(cell.value,s.title)
                else:
                    value=cell.value.isoformat() if isinstance(cell.value,dt.datetime) else cell.value
                    item['source_literal']=value
                    item['rule']=literal(value)
                if key in PARAMS:item['rule']={'op':'parameter','name':PARAMS[key]}
                if key in MANUAL:item['rule']={'op':'manual','cell':key}
                cells[cell.coordinate]=item
        if s.title=='KPI_2':
            for coord in ('C20','D20','E20'):
                cells[coord]={'unit':'amount','number_format':'#,##0','source_literal':None,'rule':{'op':'manual','cell':s.title+'!'+coord}}
        xml=ET.fromstring(z.read(f'xl/worksheets/sheet{index}.xml'))
        spec['sheets'][s.title]={'cells':cells,'merged_ranges':[m.attrib['ref'] for m in xml.findall('s:mergeCells/s:mergeCell',ns)],'bounds':[s.max_row,s.max_column]}
    w.close();z.close()
    return spec

if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('reference',type=Path);p.add_argument('--output',type=Path,required=True)
    a=p.parse_args();a.output.parent.mkdir(parents=True,exist_ok=True)
    a.output.write_text(json.dumps(build(a.reference),ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print(a.output)
