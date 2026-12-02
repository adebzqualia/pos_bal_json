"""Hand-calculated country differences and Base-only/auto compilation controls."""
from datetime import datetime
from pathlib import Path
import tempfile
import unittest
from xml.sax.saxutils import escape
from zipfile import ZipFile, ZIP_DEFLATED
from openpyxl.utils.datetime import to_excel
from positive_balance_kpi.profiles import calculate_profile, compile_profile, load_profile, matching_profiles, compare_profile_formulas, normalize_formula
from positive_balance_kpi.reader import BaseReader
from test_reader import write_fixture

PARAMETERS=dict(reporting_date='2026-06-30',currency='EUR',country='Test',stock_year=2026,amount_unit='units')


def base_fixture(path,records,optional_only=False):
    rows=[(4,{'A4':'Contract number','B4':'Amount','C4':'Date of positive balance','E4':'Decision Status','F4':'Operation system'})]
    for r,(amount,when,status) in enumerate(records,5):
        when=('n',to_excel(when)) if isinstance(when,datetime) else when
        rows.append((r,{f'A{r}':str(r),f'B{r}':('n',amount),f'C{r}':when,f'E{r}':status}))
    if optional_only:
        row=5+len(records);rows.append((row,{f'F{row}':'optional annotation'}))
    write_fixture(path,rows)


def full_fixture(path,records,profile='france',changes=None):
    """Synthetic source formulas have deliberately false cached results."""
    temporary=path.with_name('temporary_base.xlsx');base_fixture(temporary,records)
    with ZipFile(temporary) as z:base_xml=z.read('xl/worksheets/sheet1.xml')
    temporary.unlink();spec=load_profile(profile);sheets={'Base':base_xml}
    for name,data in spec['sheets'].items():
        rows={}
        for address,cell in data['cells'].items():
            value=cell.get('source_formula',cell.get('source_literal'))
            if cell.get('placeholder'):continue
            is_formula='source_formula' in cell
            if changes and name+'!'+address in changes:
                value=changes[name+'!'+address];is_formula=isinstance(value,str) and value.startswith('=')
            if value is None:continue
            if is_formula:xml=f'<c r="{address}"><f>{escape(value[1:])}</f><v>777777</v></c>'
            elif isinstance(value,(int,float)):xml=f'<c r="{address}"><v>{value}</v></c>'
            elif name=='KPI_1' and address=='G4':xml=f'<c r="{address}" t="d"><v>{value}</v></c>'
            else:xml=f'<c r="{address}" t="inlineStr"><is><t xml:space="preserve">{escape(str(value))}</t></is></c>'
            row=int(''.join(c for c in address if c.isdigit()));rows.setdefault(row,[]).append(xml)
        body=''.join(f'<row r="{r}">{"".join(cells)}</row>' for r,cells in sorted(rows.items()))
        sheets[name]=f'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{body}</sheetData></worksheet>'
    with ZipFile(path,'w',ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'+''.join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(1,len(sheets)+1))+'</Types>')
        z.writestr('_rels/.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr('xl/workbook.xml','<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'+''.join(f'<sheet name="{name}" sheetId="{i}" r:id="rId{i}"/>' for i,name in enumerate(sheets,1))+'</sheets></workbook>')
        z.writestr('xl/_rels/workbook.xml.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+''.join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in range(1,len(sheets)+1))+'</Relationships>')
        for i,xml in enumerate(sheets.values(),1):z.writestr(f'xl/worksheets/sheet{i}.xml',xml)


class CountryProfileTests(unittest.TestCase):
    def setUp(self):self.tmp=tempfile.TemporaryDirectory();self.path=Path(self.tmp.name)/'input.xlsx'
    def tearDown(self):self.tmp.cleanup()
    def calculate(self,profile,records=None,manual=None,optional_only=False):
        if records is not None:base_fixture(self.path,records,optional_only)
        return calculate_profile(self.path,PARAMETERS,profile=profile,manual_inputs=manual)
    @staticmethod
    def value(report,sheet,address):return report['sheets'][sheet]['cells'][address]['value']

    def test_france_spain_germany_first_band_includes_nonpositive(self):
        belgium=self.calculate('belgium',[(v,datetime(2026,6,1),'') for v in (-1,0,.5,2)])
        self.assertEqual(self.value(belgium,'KPI_3','C6'),1)
        for name in ('france','spain','germany'):
            with self.subTest(profile=name):
                result=self.calculate(name);self.assertEqual(self.value(result,'KPI_3','C6'),3);self.assertEqual(self.value(result,'KPI_3','D6'),-.5)

    def test_france_old_amount_start_is_1900_but_count_starts_2000(self):
        france=self.calculate('france',[(7,datetime(1990,1,1),'')])
        self.assertEqual(self.value(france,'KPI_1','B10'),7);self.assertEqual(self.value(france,'KPI_1','B18'),0)
        self.assertEqual(self.value(self.calculate('belgium'),'KPI_1','B10'),0)

    def test_france_potential_authority_refunds_only_in_stock_category(self):
        result=self.calculate('france',[(7,datetime(2024,6,1),'Potential Refund_A'),(11,datetime(2025,6,1),'potential refund_a'),(13,datetime(2026,6,1),'Potential Refund_A')])
        for address,value in [('C14',7),('D14',11),('E14',13),('C34',0)]:self.assertEqual(self.value(result,'KPI_2',address),value)
        self.assertEqual(self.value(result,'KPI_3','C11'),0);self.assertEqual(result['source']['statistics']['unknown_status_records'],0)

    def test_january_authority_boundary_not_belgian_december(self):
        belgium=self.calculate('belgium',[(7,datetime(2024,6,1),'Refund_A'),(11,datetime(2025,11,30),'Refund_A')]);self.assertEqual(self.value(belgium,'KPI_2','C14'),18)
        for name in ('france','spain','germany'):
            result=self.calculate(name);self.assertEqual(self.value(result,'KPI_2','C14'),7);self.assertNotIn('AUTHORITY_OLD_VINTAGE_DECEMBER',{x['code'] for x in result['issues']})

    def test_germany_six_bands_and_shifted_total_units(self):
        result=self.calculate('germany',[(v,datetime(2026,6,1),'Refund_A') for v in (100,500,500.01,1000,1000.01)])
        for address,value in [('C8',1),('C9',1),('C10',2),('C11',1),('C12',5),('C24',5)]:self.assertEqual(self.value(result,'KPI_3',address),value)
        self.assertEqual(result['sheets']['KPI_3']['cells']['C12']['unit']['kind'],'count');self.assertEqual(result['sheets']['KPI_3']['cells']['D24']['unit']['kind'],'amount')

    def test_germany_excel_text_dates_excluded_but_amounts_preserved(self):
        result=self.calculate('germany',[(4,datetime(2026,6,1),''),(6,'01/06/2026','')])
        for sheet,address,value in [('KPI_1','B13',4),('KPI_1','B21',1),('KPI_3','C12',2),('KPI_3','D12',10),('KPI_3','C24',1),('KPI_3','D24',4)]:self.assertEqual(self.value(result,sheet,address),value)
        self.assertEqual(result['source']['statistics']['text_positive_dates'],1);self.assertEqual(result['source']['statistics']['blank_positive_dates'],0);self.assertEqual(result['source']['reader']['text_positive_dates'],1)
        self.assertIn('TEXT_POSITIVE_DATE_EXCLUDED',{x['code'] for x in result['issues']})

    def test_optional_only_rows_skip_with_explicit_policy_and_defaults_unchanged(self):
        result=self.calculate('germany',[(4,datetime(2026,6,1),'')],optional_only=True)
        self.assertEqual(result['source']['statistics']['records'],1);self.assertEqual(result['source']['reader']['optional_only_rows'],1);self.assertEqual(len(list(BaseReader(self.path))),2)

    def test_all_new_profiles_preserve_excel_text_date_type(self):
        base_fixture(self.path,[(4,datetime(2026,6,1),''),(6,'01/06/2026','')])
        for name in ('belgium','france','spain','germany','austria'):
            with self.subTest(profile=name):
                result=self.calculate(name)
                self.assertEqual(self.value(result,'KPI_1','B13'),4)
                self.assertEqual(result['source']['statistics']['text_positive_dates'],1)

    def test_austria_manual_kpi3_never_inferred_from_base(self):
        result=self.calculate('austria',[(1000,datetime(2026,6,1),'')])
        self.assertEqual(len(result['manual_cells']),38);self.assertIsNone(self.value(result,'KPI_3','C11'));self.assertIsNone(self.value(result,'KPI_3','D23'))
        manual=self.calculate('austria',manual={'KPI_3!C11':12});self.assertEqual(self.value(manual,'KPI_3','C11'),12);self.assertIsNone(self.value(manual,'KPI_3','C23'))

    def test_reference_manual_zero_is_not_runtime_default(self):
        result=self.calculate('france',[(4,datetime(2026,6,1),'')]);cell=result['sheets']['KPI_2']['cells']['C20'];self.assertEqual(cell['source_literal'],0);self.assertIsNone(cell['value'])
        supplied=self.calculate('france',manual={'KPI_2!C20':0});self.assertEqual(supplied['sheets']['KPI_2']['cells']['C20']['status'],'manual_input');self.assertEqual(self.value(supplied,'KPI_2','C20'),0)

    def test_germany_g34_remains_formula_not_manual(self):
        result=self.calculate('germany',[(7,datetime(2026,2,1),'Refund_A')]);self.assertNotIn('KPI_2!G34',result['manual_cells']);self.assertEqual(self.value(result,'KPI_2','G34'),7)

    def test_country_required_parameters_not_inferred(self):
        base_fixture(self.path,[(4,datetime(2026,6,1),'')])
        with self.assertRaisesRegex(ValueError,'explicit parameters'):calculate_profile(self.path,{},profile='france')

    def test_unrecognized_profile_fails(self):
        with self.assertRaisesRegex(ValueError,'Unknown audited Base profile'):load_profile('portugal')

    def test_fingerprints_preserve_quoted_sheet_names_and_status_spaces(self):
        original='=SUMIFS(Base!$B:$B, Base!$C:$C,">="&\'Date calculation\'!$E6,Base!$E:$E," Refund_A ")';normalized=normalize_formula(original)
        self.assertIn("'Date calculation'",normalized);self.assertIn('" Refund_A "',normalized);self.assertNotEqual(normalized,normalize_formula(original.replace('" Refund_A "','"Refund_A"')));self.assertEqual(normalize_formula('=A1++B1'),'=A1+B1')

    def test_profile_formula_matching_detects_real_change(self):
        spec=load_profile('spain');self.assertEqual(matching_profiles(spec['source_formulas']),['spain']);self.assertTrue(compare_profile_formulas(spec,spec['source_formulas'])['matches'])
        changed=dict(spec['source_formulas']);changed['KPI_3!C6']=changed['KPI_3!C6'].replace('<=1','<=2');self.assertFalse(compare_profile_formulas(spec,changed)['matches'])

    def test_auto_compiles_formula_text_and_ignores_false_caches(self):
        full_fixture(self.path,[(25,datetime(2026,6,1),'')]);result=calculate_profile(self.path,PARAMETERS,profile='auto')
        self.assertEqual(self.value(result,'KPI_1','B13'),25);self.assertEqual(self.value(result,'KPI_1','B21'),1);self.assertEqual(result['validation_status'],'not_independently_validated');self.assertFalse(result['source']['cached_kpi_values_used']);self.assertIn('AUTO_PROFILE_NOT_INDEPENDENTLY_VALIDATED',{x['code'] for x in result['issues']});self.assertIsNone(self.value(result,'KPI_2','C20'))

    def test_auto_rejects_base_only_without_audited_profile(self):
        base_fixture(self.path,[(25,datetime(2026,6,1),'')])
        with self.assertRaisesRegex(ValueError,'Base-only files need an audited named profile'):compile_profile(self.path)

    def test_auto_rejects_unsupported_business_formula(self):
        full_fixture(self.path,[(25,datetime(2026,6,1),'')],changes={'KPI_1!B10':'=FILTER(Base!B:B,Base!B:B>0)'})
        with self.assertRaisesRegex(ValueError,'Unsupported formula at KPI_1!B10'):compile_profile(self.path)

    def test_auto_rejects_unknown_dependency(self):
        full_fixture(self.path,[(25,datetime(2026,6,1),'')],changes={'KPI_1!B10':"='External data'!B2"})
        with self.assertRaisesRegex(ValueError,'Unsupported dependency External data!B2'):compile_profile(self.path)


if __name__=='__main__':unittest.main()
