"""Exercise the actual Base-only XLSX reader and converter on synthetic rows.

The fixture is streamed directly as minimal OOXML into a temporary directory,
contains no user data, and is deleted afterwards. Timing is environment-specific.
"""
from __future__ import annotations
import argparse
from datetime import datetime
import json
from pathlib import Path
import platform
import sys
import tempfile
import time
from zipfile import ZIP_DEFLATED, ZipFile
from openpyxl.utils.datetime import to_excel

sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from positive_balance_kpi.profiles import calculate_profile

def fixture(path,rows):
    ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    with ZipFile(path,'w',ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
        z.writestr('_rels/.rels',f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr('xl/workbook.xml',f'<workbook xmlns="{ns}" xmlns:r="{rel}"><sheets><sheet name="Base" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr('xl/_rels/workbook.xml.rels',f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
        with z.open('xl/worksheets/sheet1.xml','w',force_zip64=True) as sheet:
            sheet.write((f'<worksheet xmlns="{ns}"><sheetData><row r="1">'
                         '<c r="A1" t="inlineStr"><is><t>Amount</t></is></c>'
                         '<c r="B1" t="inlineStr"><is><t>Date of positive balance</t></is></c>'
                         '<c r="C1" t="inlineStr"><is><t>Decision Status</t></is></c></row>').encode())
            serial=int(to_excel(datetime(2026,6,1)))
            for start in range(2,rows+2,2000):
                chunk=''.join(f'<row r="{i}"><c r="A{i}"><v>100</v></c><c r="B{i}"><v>{serial}</v></c>'
                              + (f'<c r="C{i}" t="inlineStr"><is><t>Refund_A</t></is></c>' if i%2==0 else '')
                              + '</row>' for i in range(start,min(start+2000,rows+2)))
                sheet.write(chunk.encode())
            sheet.write(b'</sheetData></worksheet>')

def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--rows',type=int,default=100000)
    parser.add_argument('--output',type=Path,required=True)
    parser.add_argument('--profile',choices=('belgium','france','spain','germany'),default='france')
    args=parser.parse_args()
    if not 1<=args.rows<=1048575:parser.error('--rows must be 1..1048575 (one Excel header row)')
    with tempfile.TemporaryDirectory(prefix='kpi_benchmark_') as tmp:
        source=Path(tmp)/'synthetic_base_only.xlsx';fixture(source,args.rows)
        start=time.perf_counter()
        report=calculate_profile(source,{'reporting_date':'2026-06-30','currency':'EUR','country':'Synthetic','stock_year':2026,'amount_unit':'units'},profile=args.profile)
        elapsed=time.perf_counter()-start
        count=report['sheets']['KPI_1']['cells']['B21']['value'];amount=report['sheets']['KPI_1']['cells']['B13']['value']
        assert count==args.rows,(count,args.rows)
        assert amount==args.rows*100,(amount,args.rows*100)
        assert report['source']['statistics']['records']==args.rows
        total_row=12 if args.profile=='germany' else 11
        kpi3_count=report['sheets']['KPI_3']['cells'][f'C{total_row}']['value']
        kpi3_amount=report['sheets']['KPI_3']['cells'][f'D{total_row}']['value']
        assert kpi3_count==args.rows,(kpi3_count,args.rows)
        assert kpi3_amount==args.rows*100,(kpi3_amount,args.rows*100)
        try:
            import resource
            peak=resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
            peak_mib=peak/(1024*1024 if sys.platform=='darwin' else 1024)
        except ImportError:peak_mib=None
        result={'status':'passed','scope':'Synthetic Base-only XLSX ingestion and full runtime calculation; no Excel application.',
                'version':'3.0.0','profile':args.profile,
                'synthetic_rows':args.rows,'expected_amount':args.rows*100,'actual_amount':amount,'actual_count':count,
                'kpi3_actual_count':kpi3_count,'kpi3_actual_amount':kpi3_amount,
                'decision_status_counts':report['source']['statistics']['status_counts'],
                'xlsx_bytes':source.stat().st_size,'runtime_seconds':round(elapsed,3),'process_peak_rss_mib':round(peak_mib,2) if peak_mib else None,
                'python':platform.python_version(),'platform':platform.system(),
                'caveat':'One synthetic date with alternating blank/Refund_A statuses; timing and shared-string memory vary with real files. Peak RSS includes imports/fixture creation.'}
        args.output.parent.mkdir(parents=True,exist_ok=True)
        args.output.write_text(json.dumps(result,indent=2)+'\n',encoding='utf-8')
        print(json.dumps(result,indent=2))

if __name__=='__main__':main()
