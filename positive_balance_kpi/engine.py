"""Evaluate the audited, declarative KPI rules using a single Base scan.

The aggregation plan partitions dates/amounts at the exact formula boundaries.
Separate equality bins retain Excel's inclusive-midnight semantics. This keeps
aggregation memory bounded by the rule catalogue rather than the input rows.
"""
from __future__ import annotations
from bisect import bisect_left
from calendar import monthrange
from collections import Counter
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from decimal import Decimal, ROUND_HALF_UP, localcontext
from importlib.resources import files
import json
from pathlib import Path
import re
from typing import Any
from .reader import BaseReader, BaseDataError, parse_number

ZERO = Decimal(0)

def json_value(value):
    if isinstance(value, Decimal): return int(value) if value == value.to_integral_value() else float(value)
    if isinstance(value, datetime): return value.isoformat()
    if isinstance(value, date): return value.isoformat()
    return value

def load_rules():
    return json.loads(files('positive_balance_kpi').joinpath('rules.json').read_text(encoding='utf-8'))

def month_shift(value: datetime, months: int) -> datetime:
    number = value.year * 12 + value.month - 1 + int(months)
    year, zero_month = divmod(number, 12)
    return value.replace(year=year, month=zero_month+1,
                         day=min(value.day, monthrange(year,zero_month+1)[1]))

@dataclass(frozen=True)
class Parameters:
    reporting_date: datetime
    currency: str
    country: str
    stock_year: int
    amount_unit: str

    def __post_init__(self):
        if isinstance(self.reporting_date,date) and not isinstance(self.reporting_date,datetime):
            object.__setattr__(self,'reporting_date',datetime.combine(self.reporting_date,time()))
        if not isinstance(self.reporting_date,datetime) or self.reporting_date.tzinfo is not None or self.reporting_date.time()!=time():
            raise ValueError('reporting_date must be a timezone-free calendar date at midnight')
        if not re.fullmatch('[A-Z]{3}',self.currency): raise ValueError('currency must be an explicit uppercase three-letter code, for example EUR')
        if not isinstance(self.country,str) or not self.country.strip(): raise ValueError('country must be explicitly supplied')
        if isinstance(self.stock_year,bool) or not isinstance(self.stock_year,int) or not 2001<=self.stock_year<=9998:
            raise ValueError('stock_year must be an integer from 2001 to 9998')
        if self.amount_unit not in ('units','thousands'): raise ValueError('amount_unit must be units or thousands')
        if not 1901<=self.reporting_date.year<=9998: raise ValueError('reporting_date year must be from 1901 to 9998')

    def as_dict(self):
        return {key:json_value(getattr(self,key)) for key in self.__dataclass_fields__}

@dataclass
class Result:
    value: Any = None
    status: str = 'computed'
    missing: tuple[str,...] = ()
    reason: str | None = None

    @property
    def available(self): return self.status not in ('unavailable','undefined','error')

def refs(rule):
    if isinstance(rule,dict):
        if rule.get('op')=='ref': yield rule['cell']
        for value in rule.values(): yield from refs(value)
    elif isinstance(rule,list):
        for value in rule: yield from refs(value)

def nodes(rule,operation):
    if isinstance(rule,dict):
        if rule.get('op')==operation: yield rule
        for value in rule.values(): yield from nodes(value,operation)
    elif isinstance(rule,list):
        for value in rule: yield from nodes(value,operation)

def key_for(rule): return json.dumps(rule,sort_keys=True,separators=(',',':'))

class Resolver:
    def __init__(self,spec,parameters,manual_inputs=None):
        self.spec=spec;self.parameters=parameters;self.cache={};self.active=set();self.plan=None
        self.cells={f'{sheet}!{coord}':cell for sheet,data in spec['sheets'].items() for coord,cell in data['cells'].items()}
        self.manual={}
        for key,value in (manual_inputs or {}).items():
            if key not in spec['manual_cells']: raise ValueError(f'Unknown manual input {key!r}; accepted cells: {spec["manual_cells"]}')
            self.manual[key]=parse_number(value)

    def cell(self,key):
        if key in self.cache:return self.cache[key]
        if key in self.active:raise ValueError(f'Circular rule dependency: {key}')
        if key not in self.cells:raise ValueError(f'Unconfigured dependency {key}')
        self.active.add(key)
        try: result=self.evaluate(self.cells[key]['rule'])
        finally: self.active.remove(key)
        self.cache[key]=result;return result

    def evaluate(self,rule):
        op=rule['op']
        if op=='literal':
            value=rule['value']
            if rule.get('type')=='datetime':value=datetime.fromisoformat(value)
            elif rule.get('type')=='decimal':value=Decimal(str(value))
            return Result(value,'literal')
        if op=='parameter':return Result(getattr(self.parameters,rule['name']),'parameter')
        if op=='manual':
            key=rule['cell'];value=self.manual.get(key)
            return Result(value,'manual_input') if value is not None else Result(None,'unavailable',(key,),'missing_manual_input')
        if op=='ref':return self.cell(rule['cell'])
        if op=='aggregate':
            if self.plan is None:raise ValueError('Aggregate requested before the Base scan')
            return Result(self.plan.query(rule))
        if op=='date':
            year=self.evaluate(rule['year'])
            if not year.available:return year
            return Result(datetime(int(year.value),rule['month'],rule['day']))
        if op in ('sum','concat'):children=[self.evaluate(x) for x in rule['args']]
        elif op in ('neg','pos'):children=[self.evaluate(rule['arg'])]
        elif op in ('edate','eomonth'):children=[self.evaluate(rule['date']),self.evaluate(rule['months'])]
        else:children=[self.evaluate(rule['left']),self.evaluate(rule['right'])]
        blocked=[child for child in children if not child.available]
        if blocked:
            missing=tuple(sorted({key for child in blocked for key in child.missing}))
            return Result(None,'unavailable',missing,'unavailable_dependency')
        values=[c.value for c in children]
        if op=='sum':return Result(sum(values,ZERO))
        if op=='concat':return Result(''.join(str(v) for v in values))
        if op=='neg':return Result(-values[0])
        if op=='pos':return Result(+values[0])
        left,right=values
        if op in ('edate','eomonth'):
            shifted=month_shift(left,int(right))
            if op=='eomonth':shifted=shifted.replace(day=monthrange(shifted.year,shifted.month)[1],hour=0,minute=0,second=0,microsecond=0)
            return Result(shifted)
        if op=='add':
            if isinstance(left,datetime):return Result(left+timedelta(days=float(right)))
            return Result(left+right)
        if op=='subtract':return Result(left-right)
        if op=='multiply':return Result(left*right)
        if op=='divide':
            if right==0:return Result(None,'undefined',(),'division_by_zero')
            return Result(Decimal(str(left))/Decimal(str(right)))
        raise ValueError(f'Unsupported rule operation {op!r}')

class AggregationPlan:
    def __init__(self,resolver):
        self.queries={};bounds={'positive_date':set(),'amount':set()};self.statuses={''}
        for cell in resolver.cells.values():
            for rule in nodes(cell['rule'],'aggregate'):
                query={'measure':rule['measure'],'filters':[]}
                for condition in rule['filters']:
                    result=resolver.evaluate(condition['bound'])
                    if not result.available:raise ValueError('Aggregate boundary is unavailable')
                    field=condition['field'];bound=result.value
                    if field=='decision_status':
                        if condition['operator']!='=':raise ValueError('Unsupported status operator')
                        bound=str(bound).casefold();self.statuses.add(bound)
                    else:bounds[field].add(bound)
                    query['filters'].append({'field':field,'operator':condition['operator'],'value':bound})
                dimensions={c['field'] for c in query['filters'] if c['field']!='decision_status'}
                if len(dimensions)!=1:raise ValueError('A query must use exactly one ordered dimension')
                query['dimension']=dimensions.pop();self.queries[key_for(rule)]=query
        self.boundaries={key:sorted(values) for key,values in bounds.items()}
        self.bound_positions={key:{value:i for i,value in enumerate(values)} for key,values in self.boundaries.items()}
        self.buckets={dimension:{status: [[0,ZERO] for _ in range(len(values)*2+1)] for status in self.statuses|{'__other__'}} for dimension,values in self.boundaries.items()}
        self.statistics={'records':0,'valid_positive_dates':0,'blank_positive_dates':0,'error_positive_dates':0,
                         'blank_amounts':0,'negative_amounts':0,'zero_amounts':0,'amount_sum':ZERO,
                         'non_midnight_dates':0,'unknown_status_records':0,'status_counts':{},'unknown_status_examples':[]}
        self.statistics.update({'first_positive_date':None,'last_positive_date':None})
        self._status_counts=Counter();self._answers={}

    def add(self,record):
        stats=self.statistics;stats['records']+=1
        status=record.decision_status.casefold()
        group=status if status in self.statuses else '__other__'
        self._status_counts[group]+=1
        if group=='__other__':
            stats['unknown_status_records']+=1
            if len(stats['unknown_status_examples'])<10 and record.decision_status not in stats['unknown_status_examples']:
                stats['unknown_status_examples'].append(record.decision_status)
        amount=record.amount
        if amount is None:stats['blank_amounts']+=1
        else:
            stats['amount_sum']+=amount
            stats['negative_amounts']+=amount<0;stats['zero_amounts']+=amount==0
        if record.positive_date_kind=='valid' and record.positive_date is not None:
            stats['valid_positive_dates']+=1
            stats['non_midnight_dates']+=record.positive_date.time()!=time()
            stats['first_positive_date']=min(stats['first_positive_date'],record.positive_date) if stats['first_positive_date'] else record.positive_date
            stats['last_positive_date']=max(stats['last_positive_date'],record.positive_date) if stats['last_positive_date'] else record.positive_date
        elif record.positive_date_kind=='error':stats['error_positive_dates']+=1
        else:stats['blank_positive_dates']+=1
        for dimension,value in (('positive_date',record.positive_date),('amount',amount)):
            if value is None:continue
            boundaries=self.boundaries[dimension];i=bisect_left(boundaries,value)
            bucket=2*i+(1 if i<len(boundaries) and boundaries[i]==value else 0)
            pair=self.buckets[dimension][group][bucket];pair[0]+=1;pair[1]+=amount if amount is not None else ZERO

    def finish(self): self.statistics['status_counts']=dict(self._status_counts)

    def query(self,rule):
        key=key_for(rule)
        if key in self._answers:return self._answers[key]
        query=self.queries[key];dimension=query['dimension'];status=None;low=0;high=len(self.boundaries[dimension])*2
        for condition in query['filters']:
            if condition['field']=='decision_status':status=condition['value'];continue
            index=self.bound_positions[dimension][condition['value']];equal=2*index+1;op=condition['operator']
            if op=='>=':low=max(low,equal)
            elif op=='>':low=max(low,equal+1)
            elif op=='<=':high=min(high,equal)
            elif op=='<':high=min(high,equal-1)
            elif op=='=':low=max(low,equal);high=min(high,equal)
            else:raise ValueError(f'Unsupported ordered comparison {op}')
        groups=[self.buckets[dimension][status]] if status is not None else self.buckets[dimension].values()
        measure=0 if query['measure']=='count' else 1
        answer=sum((row[measure] for group in groups for row in group[low:high+1]),0 if measure==0 else ZERO) if high>=low else (0 if measure==0 else ZERO)
        self._answers[key]=answer;return answer

    def describe(self,rule):
        query=self.queries[key_for(rule)]
        return {'measure':query['measure'],'filters':[{**condition,'value':json_value(condition['value'])} for condition in query['filters']]}

REFERENCE_ISSUES=[
    ('AUTHORITY_OLD_VINTAGE_DECEMBER','KPI_2!C14','Old-vintage authority refunds use < 1 December of the prior stock year, overlapping the prior-year column. The original cutoff is retained.'),
    ('MANUAL_REFUND_EXCEPTION','KPI_2!G34','The reference contains a hardcoded zero in this monthly Refund_A cell. An explicit manual value is required; no neighboring formula is substituted.'),
    ('HISTORY_NOT_IN_BASE','KPI_2!C20:E21','Prior-month remaining balances C20:E20 cannot be reconstructed from this snapshot. Dependent ratios remain unavailable without explicit values.'),
    ('NONPOSITIVE_FIRST_AMOUNT_BAND','KPI_3!C6:D6','The count requires amount > 0, but the amount sum only requires amount <= 1. The two populations are preserved.'),
    ('MONTHLY_PERIOD_LABEL_CONFLICT','KPI_2!F23','The label says Excluding current period, but the formulas include the reporting month plus five preceding months.'),
    ('FEBRUARY_28_CUTOFF','KPI_1!D12,D20','The current-year February filters end at February 28, including in leap years.'),
    ('INCLUSIVE_MIDNIGHT_BOUNDARIES','KPI_1;KPI_2;KPI_3','Annual and monthly <= last-day criteria end at midnight. Later timestamps on that date are excluded from those formulas.'),
    ('COUNT_AMOUNT_PERIOD_DIFFERENCE','KPI_2!C27:H31','Monthly counts use differences of >= start criteria; amounts and blank-status subtractions use <= month-end midnight. Current count ends before reporting_date + 1 day.'),
    ('FIXED_HISTORY_YEARS','KPI_3!B13:B22','The history rows are the literal years <2018 and 2018 through 2026; they do not roll with the report date.'),
    ('OLD_STOCK_POPULATION_DIFFERENCE','KPI_1!B10,B18;KPI_2!C13:C15','Old stock starts at 2000-01-01, while old processed amounts have no lower bound.'),
    ('PROCESSED_STATUS_POPULATION_DIFFERENCE','KPI_2!C30:H37','Processed counts include nonblank statuses, whereas processed amounts recognize only Refund_C, Refund_A and No refund (case-insensitive, whitespace preserved).'),
    ('NO_AS_OF_FILTER','KPI_1;KPI_2;KPI_3','Reporting date is not a global as-of filter. Only the source formulas\' stated date predicates are applied; decision date and closed/processed flags are unused.'),
    ('UNUSED_BROKEN_DEFINED_NAME','_Deb1','The reference defines _Deb1 as a broken reference, but no KPI formula uses it.'),
]

def serialize_cell(key,item,result,resolver):
    unit=item['unit']
    if unit=='amount':unit={'kind':'amount','currency':resolver.parameters.currency,'scale':1000 if resolver.parameters.amount_unit=='thousands' else 1}
    elif unit=='ratio':unit={'kind':'percentage','storage':'fraction','display':'percent'}
    elif unit=='count':unit={'kind':'count','basis':'rows, not distinct contract numbers'}
    else:unit={'kind':'date' if isinstance(result.value,(date,datetime)) else 'label'}
    out={'value':json_value(result.value),'status':result.status,'unit':unit,'number_format':item['number_format']}
    if 'source_formula' in item:out['source_formula']=item['source_formula']
    if 'source_literal' in item:out['source_literal']=item['source_literal']
    out['dependencies']=sorted(set(refs(item['rule'])))
    if result.missing:out['missing_inputs']=list(result.missing)
    if result.reason:out['reason']=result.reason
    if isinstance(result.value,Decimal):out['exact_decimal']=str(result.value)
    if item['unit']=='ratio' and result.available:
        number=Decimal(str(result.value));out['percentage_value']=json_value(number*100)
        out['display_value']=str((number*100).quantize(Decimal(1),rounding=ROUND_HALF_UP))+'%'
    elif item['unit'] in ('amount','count') and result.available:
        out['display_value']=format(Decimal(str(result.value)).quantize(Decimal(1),rounding=ROUND_HALF_UP),',.0f')
    elif isinstance(result.value,datetime):out['display_value']=result.value.strftime('%b-%y' if item['number_format']=='mmm-yy' else '%m-%d-%y')
    elif result.available:out['display_value']=str(result.value)
    out['aggregations']=[resolver.plan.describe(rule) for rule in nodes(item['rule'],'aggregate')]
    return out

def calculate(input_path: str | Path, parameters: Parameters, *, manual_inputs=None,
              header_row=None, column_map=None):
    """Return a JSON-serializable report. Only Base is read from input_path."""
    from .layout import make_sections
    spec=load_rules()
    with localcontext() as context:
        context.prec=50
        resolver=Resolver(spec,parameters,manual_inputs);plan=AggregationPlan(resolver)
        with BaseReader(input_path,header_row=header_row,column_map=column_map,strict=True) as reader:
            for record in reader:plan.add(record)
            metadata=dict(reader.metadata);reader_issues=list(reader.issues)
        plan.finish();resolver.plan=plan
        issues=[{'code':code,'severity':'warning','cells':cell,'message':message} for code,cell,message in REFERENCE_ISSUES]
        issues.extend(reader_issues)
        for stat,code,message in (
            ('blank_amounts','BLANK_AMOUNTS','Blank amounts contribute no money to sums but their rows can contribute to date-based counts.'),
            ('blank_positive_dates','BLANK_POSITIVE_DATES','Blank dates are excluded from date criteria; their records remain eligible for amount-only formulas.'),
            ('non_midnight_dates','TIMESTAMP_BOUNDARY_EFFECT','Date values include times; exact midnight boundaries are retained and may make monthly counts and sums use different populations.'),
        ):
            if plan.statistics[stat]:issues.append({'code':code,'severity':'warning','count':plan.statistics[stat],'message':message})
        missing=[key for key in spec['manual_cells'] if resolver.manual.get(key) is None]
        for key in missing:issues.append({'code':'MISSING_MANUAL_INPUT','severity':'warning','cells':key,'message':'No explicit value supplied; affected result and dependent results are unavailable.'})
        if plan.statistics['unknown_status_records']:
            issues.append({'code':'UNKNOWN_DECISION_STATUSES','severity':'warning','count':plan.statistics['unknown_status_records'],'examples':plan.statistics['unknown_status_examples'],'message':'Unrecognized nonblank statuses affect count and amount measures differently. No normalization other than case folding was applied.'})
        if parameters.reporting_date.day!=monthrange(parameters.reporting_date.year,parameters.reporting_date.month)[1]:
            issues.append({'code':'MIDMONTH_REPORTING','severity':'warning','message':'Current-month count ends at reporting date + 1 day, but amount formulas include the full calendar month through its last midnight.'})
        if parameters.stock_year!=parameters.reporting_date.year:
            issues.append({'code':'STOCK_YEAR_DIFFERS_FROM_REPORT','severity':'warning','message':'The independently supplied stock year differs from the reporting year. Both inputs are retained.'})
        if parameters.currency!='EUR' or parameters.amount_unit!='units':
            issues.append({'code':'SOURCE_CURRENCY_LABELS_DIFFER','severity':'warning','message':'Original EUR/€ source labels are preserved. The explicit unit fields describe the supplied currency/scale. No FX or scale conversion is performed; 1/10/100/1000 thresholds apply to raw input amounts.'})
        kpis={};helper={}
        for sheet,data in spec['sheets'].items():
            cells={coord:serialize_cell(f'{sheet}!{coord}',item,resolver.cell(f'{sheet}!{coord}'),resolver) for coord,item in data['cells'].items()}
            if sheet.startswith('KPI_'):
                kpis[sheet]={'sheet_name':sheet,'merged_ranges':data['merged_ranges'],'cells':cells}
            else:helper[sheet]={'cells':cells}
        for sheet,kpi in kpis.items():kpi['sections']=make_sections(sheet,kpi['cells'],helper,parameters)
        unavailable=[f'{sheet}!{coord}' for sheet,kpi in kpis.items() for coord,cell in kpi['cells'].items() if cell['status'] in ('unavailable','undefined','error')]
        undefined=[f'{sheet}!{coord}' for sheet,kpi in kpis.items() for coord,cell in kpi['cells'].items() if cell.get('reason')=='division_by_zero']
        if undefined:issues.append({'code':'ZERO_DENOMINATORS','severity':'warning','cells':undefined,'message':'Undefined ratios are null, never zero or non-standard JSON NaN/Infinity.'})
        for column,kind in (('C','counts'),('D','amounts')):
            bands=kpis['KPI_3']['cells'][column+'11']['value'];vintages=kpis['KPI_3']['cells'][column+'23']['value']
            if bands is not None and vintages is not None and abs(bands-vintages)>1e-9:
                issues.append({'code':'KPI3_TOTALS_DIFFER','severity':'warning','cells':[f'KPI_3!{column}11',f'KPI_3!{column}23'],
                               'message':f'The amount-band and fixed-vintage {kind} differ under the original filters. No balancing adjustment was applied.'})
        return {'schema_version':'1.0','template_id':spec['template_id'],'reference_sha256':spec['reference_sha256'],
                'input_file':Path(input_path).name,'parameters':parameters.as_dict(),
                'calculation_policy':'Original reference formula boundaries and category rules; unavailable manual/historical inputs propagate null.',
                'source':{'worksheet':'Base','reader':metadata,'statistics':{k:json_value(v) for k,v in plan.statistics.items()},
                          'fields_used':spec['base_fields'],'other_sheets_read':False},
                'completeness':{'status':'partial' if unavailable else 'complete','missing_manual_inputs':missing,'unavailable_cells':unavailable,
                                'scope':'Completeness of configured output cells; source population completeness cannot be established from a reduced Base.'},
                'issues':issues,'kpis':kpis,'derived_date_helpers':helper}
