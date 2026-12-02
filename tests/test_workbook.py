"""Meaningful ZIP/XML fixtures for direct extraction and source routing."""
from __future__ import annotations

import json
from pathlib import Path
import tempfile
import unittest
from xml.sax.saxutils import escape, quoteattr
from zipfile import ZipFile

from positive_balance_kpi.workbook import read_workbook, WorkbookReadError


MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
DOCREL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def cell(address, value=None, *, formula=None, kind="n", style=0, cache=True, attributes=""):
    form = "" if formula is None else f"<f{attributes}>{escape(formula)}</f>"
    value_xml = "" if not cache else f"<v>{escape('' if value is None else str(value))}</v>"
    return f'<c r="{address}" t="{kind}" s="{style}">{form}{value_xml}</c>'


def worksheet(cells, *, dimension="A1:D24", merges=()):
    merger = "" if not merges else '<mergeCells>' + ''.join(f'<mergeCell ref="{r}"/>' for r in merges) + '</mergeCells>'
    return f'<worksheet xmlns="{MAIN}"><dimension ref="{dimension}"/><sheetData><row r="1">{cells}</row></sheetData>{merger}</worksheet>'


def write_book(path, sheets, *, names=(), date1904=False, extra_parts=None):
    sheet_xml, relation_xml = [], []
    for index, (name, _) in enumerate(sheets):
        sheet_xml.append(f'<sheet name={quoteattr(name)} sheetId="{index + 1}" r:id="rId{index}"/>')
        relation_xml.append(f'<Relationship Id="rId{index}" Type="{DOCREL}/worksheet" Target="worksheets/custom_{index}.xml"/>')
    defined = ''.join(f'<definedName name={quoteattr(name)}{(" localSheetId=" + quoteattr(str(scope))) if scope is not None else ""}>{escape(value)}</definedName>' for name, value, scope in names)
    workbook = f'<workbook xmlns="{MAIN}" xmlns:r="{DOCREL}"><workbookPr date1904="{int(date1904)}"/><sheets>{"".join(sheet_xml)}</sheets><definedNames>{defined}</definedNames></workbook>'
    styles = f'<styleSheet xmlns="{MAIN}"><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs></styleSheet>'
    with ZipFile(path, 'w') as archive:
        archive.writestr('xl/workbook.xml', workbook)
        archive.writestr('xl/_rels/workbook.xml.rels', f'<Relationships xmlns="{REL}">{"".join(relation_xml)}</Relationships>')
        archive.writestr('xl/styles.xml', styles)
        for index, (_, xml) in enumerate(sheets):
            archive.writestr(f'xl/worksheets/custom_{index}.xml', xml)
        for key, value in (extra_parts or {}).items():
            archive.writestr(key, value)


class WorkbookTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.path = Path(self.tmp.name) / 'report.xlsx'

    def tearDown(self):
        self.tmp.cleanup()

    def test_base_xml_never_opened_and_transitive_scoped_name_traced(self):
        write_book(self.path, [
            ('Base', 'NOT EVEN VALID XML'),
            ('Helper', worksheet(cell('B2', 17, formula='SUM(Base!B:B)'))),
            ('KPI_1', worksheet(cell('B13', 17, formula='SelectedTotal'))),
            ('KPI_2', worksheet(cell('B17', 17, formula='KPI_1!B13'))),
            ('KPI_3', worksheet(cell('C11', 9))),
        ], names=[('SelectedTotal', '0', None), ('SelectedTotal', 'Helper!$B$2', 2)])
        report = read_workbook(self.path, include_support=False)
        self.assertEqual(report['classification']['mode'], 'hybrid')
        self.assertTrue(report['classification']['verified'])
        self.assertEqual(report['classification']['per_sheet']['KPI_1']['base_dependent_metric_cells'], ['B13'])
        self.assertEqual(report['classification']['per_sheet']['KPI_2']['base_dependent_metric_cells'], ['B17'])
        self.assertFalse(report['classification']['per_sheet']['KPI_3']['depends_on_base'])
        self.assertNotIn('Helper', report['sheets'])
        self.assertFalse(report['base_rows_read'])

    def test_base_linked_text_heading_does_not_make_metrics_base_driven(self):
        write_book(self.path, [('Base', 'NOT XML'), ('KPI_1', worksheet(
            cell('A1', 'A country', formula='Base!A1', kind='str') + cell('B13', 8)))])
        report = read_workbook(self.path)
        self.assertEqual(report['classification']['mode'], 'non_base')
        self.assertEqual(report['classification']['per_sheet']['KPI_1']['all_base_dependent_formula_cells'], ['A1'])

    def test_zero_missing_cache_empty_string_and_errors_remain_distinct(self):
        write_book(self.path, [('KPI_1', worksheet(
            cell('B10', 0, formula='SUM(0)') +
            cell('B11', formula='SUM(1)', cache=False) +
            cell('B12', '', formula='IF(1=1,"",1)', kind='str') +
            cell('B13', '#DIV/0!', formula='1/0', kind='e') +
            cell('A14', '#N/A', kind='e')))])
        report = read_workbook(self.path)
        cells = report['sheets']['KPI_1']['cells']
        self.assertEqual((cells['B10']['value'], cells['B10']['status']), (0, 'reported'))
        self.assertEqual((cells['B11']['value'], cells['B11']['reason']), (None, 'missing_formula_cache'))
        self.assertEqual((cells['B12']['value'], cells['B12']['status'], cells['B12']['cache_present']), ('', 'reported', True))
        self.assertEqual((cells['B13']['value'], cells['B13']['status'], cells['B13']['excel_error']), (None, 'error', '#DIV/0!'))
        self.assertEqual(cells['A14']['source_literal'], '#N/A')
        json.dumps(report, allow_nan=False)

    def test_dates_respect_epoch_and_literals_preserve_whitespace(self):
        write_book(self.path, [('KPI_1', worksheet(
            cell('G4', 1, style=1) + cell('A7', '  Original label  ', kind='str') + cell('B13', '1234.5600')))], date1904=True)
        cells = read_workbook(self.path)['sheets']['KPI_1']['cells']
        self.assertEqual(cells['G4']['value'], '1904-01-02T00:00:00')
        self.assertEqual(cells['G4']['data_type'], 'd')
        self.assertEqual(cells['A7']['value'], '  Original label  ')
        self.assertEqual(cells['B13']['value'], 1234.56)
        self.assertEqual(cells['B13']['exact_decimal'], '1234.5600')

    def test_sparse_cells_ignore_enormous_formatted_dimensions(self):
        write_book(self.path, [('KPI_1', worksheet(cell('B13', 1), dimension='A1:XFD1048576', merges=['A7:N7']))])
        data = read_workbook(self.path)['sheets']['KPI_1']
        self.assertEqual(list(data['cells']), ['B13'])
        self.assertEqual(data['bounds'], [13, 2])
        self.assertEqual(data['merged_ranges'], ['A7:N7'])
        self.assertEqual(data['declared_range'], 'A1:XFD1048576')

    def test_shared_formula_is_expanded_before_dependency_classification(self):
        write_book(self.path, [('Base', 'NOT XML'), ('KPI_1', worksheet(
            cell('B10', 10, formula='Base!B10', attributes=' t="shared" si="0" ref="B10:B11"') +
            cell('B11', 11, formula='', attributes=' t="shared" si="0"')))])
        report = read_workbook(self.path)
        self.assertEqual(report['sheets']['KPI_1']['cells']['B11']['source_formula'], '=Base!B11')
        self.assertEqual(report['classification']['per_sheet']['KPI_1']['base_dependent_metric_cells'], ['B10', 'B11'])

    def test_country_prefixed_kpis_are_kept(self):
        write_book(self.path, [('KPI_1', worksheet(cell('B13', 12))), ('DEN_KPI_1', worksheet(cell('B13', 5))),
                               ('SWE_KPI_2', worksheet(cell('B17', 7))), ('Parameters', worksheet(cell('A1', 42)))])
        report = read_workbook(self.path, include_support=False)
        self.assertEqual(set(report['sheets']), {'KPI_1', 'DEN_KPI_1', 'SWE_KPI_2'})
        self.assertEqual(report['classification']['mode'], 'non_base')

    def test_non_kpi_workbook_is_explicitly_alternate(self):
        write_book(self.path, [('Project monitoring', worksheet(cell('A1', 'Project', kind='str'))),
                               ('Planning', worksheet(cell('B1', 3))), ('Quantitative follow up', worksheet(cell('C1', 8)))])
        report = read_workbook(self.path, include_support=False)
        self.assertEqual(report['classification']['mode'], 'alternate')
        self.assertEqual(len(report['sheets']), 3)
        self.assertFalse(report['classification']['base_present'])

    def test_dynamic_external_broken_and_unknown_names_are_unresolved(self):
        write_book(self.path, [('KPI_1', worksheet(
            cell('B10', 1, formula='INDIRECT("Base!B1")') +
            cell('B11', 2, formula="'[Other.xlsx]Base'!B1") +
            cell('B12', 3, formula='MissingName') +
            cell('B13', '#REF!', formula='#REF!', kind='e')))])
        report = read_workbook(self.path)
        reasons = {item['reason'] for item in report['classification']['unresolved']}
        self.assertTrue({'dynamic_reference', 'external_or_structured_reference', 'unresolved_name_or_reference', 'broken_reference'} <= reasons)
        self.assertFalse(report['classification']['verified'])

    def test_three_dimensional_range_and_case_insensitive_cells(self):
        write_book(self.path, [('Base', 'NOT XML'), ('Other', worksheet(cell('A1', 7))),
                               ('KPI_1', worksheet(cell('B13', 8, formula='SUM(Base:Other!A1)'))),
                               ('KPI_2', worksheet(cell('B17', 8, formula='kpi_1!b13')))])
        report = read_workbook(self.path)
        self.assertTrue(report['classification']['verified'])
        self.assertTrue(report['classification']['per_sheet']['KPI_2']['depends_on_base'])

    def test_comments_preserved_without_changing_cell_value(self):
        comments = f'<comments xmlns="{MAIN}"><authors><author>Reviewer</author></authors><commentList><comment ref="B13" authorId="0"><text><t>Manual amount</t></text></comment></commentList></comments>'
        relations = f'<Relationships xmlns="{REL}"><Relationship Id="comments" Type="{DOCREL}/comments" Target="../comments/comment1.xml"/></Relationships>'
        write_book(self.path, [('KPI_1', worksheet(cell('B13', 10)))], extra_parts={
            'xl/worksheets/_rels/custom_0.xml.rels': relations, 'xl/comments/comment1.xml': comments})
        data = read_workbook(self.path)['sheets']['KPI_1']
        self.assertEqual(data['cells']['B13']['value'], 10)
        self.assertEqual(data['cells']['B13']['comment'], {'text': 'Manual amount', 'author': 'Reviewer'})

    def test_corrupt_file_fails_visibly(self):
        self.path.write_bytes(b'not an XLSX')
        with self.assertRaises(WorkbookReadError):
            read_workbook(self.path)


if __name__ == '__main__':
    unittest.main()
