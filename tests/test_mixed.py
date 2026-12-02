"""End-to-end routing and folder controls with synthetic workbooks only."""
from __future__ import annotations

from contextlib import redirect_stderr, redirect_stdout
from datetime import datetime
import io
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from positive_balance_kpi.cli import ConfigurationError
from positive_balance_kpi.mixed import process_file, run_folder
from positive_balance_kpi.unified import SECTION_NAMES
from test_profiles import base_fixture, full_fixture
from test_unified import example_sheets
from test_workbook import cell, worksheet, write_book


PACKAGE_ROOT = Path(__file__).resolve().parents[1]
PARAMETERS = {'reporting_date': '2026-06-30', 'stock_year': 2026, 'country': 'Example',
              'currency': 'EUR', 'amount_unit': 'units'}
RECORDS = [(100, datetime(2024, 6, 1), 'Refund_C'), (200, datetime(2025, 6, 1), ''),
           (50, datetime(2026, 1, 1), 'Refund_C'), (20, datetime(2026, 2, 1), 'Refund_A'),
           (30, datetime(2026, 3, 1), 'No Refund'), (40, datetime(2026, 4, 1), ''),
           (50, datetime(2026, 5, 1), 'Refund_C'), (60, datetime(2026, 6, 1), '')]
MANUAL = {'KPI_2!C20': 0, 'KPI_2!D20': 0, 'KPI_2!E20': 0, 'KPI_2!G34': 0}


def direct_fixture(path, *, modifications=None, unused_base=False):
    sheets = example_sheets()
    for key, value in (modifications or {}).items():
        name, address = key.rsplit('!', 1)
        sheets[name]['cells'][address] = value
    output = [('Base', 'THIS BASE XML MUST NOT BE OPENED')] if unused_base else []
    for name, sheet in sheets.items():
        xml = []
        for address, item in sheet['cells'].items():
            value = item.get('value')
            formula = item.get('source_formula')
            if formula is not None: formula = formula.removeprefix('=')
            error = item.get('excel_error')
            kind = 'e' if error else 'n' if isinstance(value, (int, float)) or value is None else 'str'
            xml.append(cell(address, error or value, formula=formula, kind=kind,
                            cache=item.get('reason') != 'missing_formula_cache'))
        output.append((name, worksheet(''.join(xml), merges=sheet.get('merged_ranges', []))))
    write_book(path, output)


class MixedTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.input = self.root / 'Q2_2026'
        (self.input / 'base').mkdir(parents=True)
        (self.input / 'non_base').mkdir()
        self.output = self.root / 'results'

    def tearDown(self):
        self.tmp.cleanup()

    def base_file(self, name='base/Example.xlsx'):
        path = self.input / name
        path.parent.mkdir(parents=True, exist_ok=True)
        base_fixture(path, RECORDS)
        return path

    def direct_file(self, name='non_base/Reported.xlsx', **kwargs):
        path = self.input / name
        path.parent.mkdir(parents=True, exist_ok=True)
        direct_fixture(path, **kwargs)
        return path

    def config(self, *, defaults=None, files=None, expected=None, extra=None):
        value = {'defaults': defaults if defaults is not None else {**PARAMETERS, 'profile': 'belgium'}}
        if files is not None: value['files'] = files
        if expected is not None: value['expected_files'] = expected
        value.update(extra or {})
        path = self.input / 'config.json'
        path.write_text(json.dumps(value), encoding='utf-8')
        return path

    def run_folder(self, **kwargs):
        with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
            return run_folder(self.input, output_directory=self.output, **kwargs)

    @staticmethod
    def value(report, sheet, address):
        return report['source_sheets'][sheet]['cells'][address]['value']

    def test_base_only_and_reported_files_have_same_six_section_schema(self):
        calculated = process_file(self.base_file(), folder='base', options={**PARAMETERS, 'profile': 'belgium'})
        reported = process_file(self.direct_file(), folder='non_base', options=PARAMETERS)
        for report in [calculated, reported]:
            self.assertEqual(report['schema_version'], '3.0')
            self.assertEqual(set(report['kpis']), set(SECTION_NAMES))
            for key, section_ids in SECTION_NAMES.items():
                self.assertEqual(set(report['kpis'][key]['sections']), set(section_ids))
        self.assertEqual(self.value(calculated, 'KPI_1', 'B13'), 550)
        self.assertEqual(self.value(calculated, 'KPI_3', 'D11'), 320)
        self.assertTrue(calculated['source']['base_records_read'])
        self.assertFalse(reported['source']['base_records_read'])
        self.assertEqual(reported['source']['sheet_methods']['KPI_3'], 'reported_cells')

    def test_full_base_formula_caches_are_ignored_and_recomputed(self):
        path = self.input / 'base/France.xlsx'
        full_fixture(path, RECORDS, profile='france')
        report = process_file(path, folder='base', options={**PARAMETERS, 'profile': 'auto'})
        self.assertEqual(self.value(report, 'KPI_1', 'B13'), 550)
        self.assertNotEqual(self.value(report, 'KPI_1', 'B13'), 777777)
        self.assertEqual(report['source']['sheet_methods']['KPI_1'], 'Base_calculation')
        self.assertEqual(report['source']['cached_formula_freshness'], 'not_used_for_Base_calculations')
        self.assertIn('AUTO_PROFILE_NOT_INDEPENDENTLY_VALIDATED', {i['code'] for i in report['quality']['issues']})

    def test_nordics_header_and_column_overrides_reach_the_base_reader(self):
        from openpyxl import Workbook
        from positive_balance_kpi.nordics import load_nordics_rules
        path = self.input / 'base/Any_filename.xlsx'
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = 'Base'
        headers = ['Balance local', 'Market', 'Booked on', 'Outcome', 'Balance EUR']
        # A repeated preamble header makes explicit header selection observable.
        for row in (2, 7):
            for col, header in enumerate(headers, 1):
                sheet.cell(row, col, header)
        for col, value in enumerate([100, 'Denmark', datetime(2026, 6, 1), '', 10], 1):
            sheet.cell(8, col, value)
        workbook.save(path)
        workbook.close()
        options = {**PARAMETERS, 'profile': 'nordics', 'country': 'Nordics',
                   'header_row': 7,
                   'column_map': {'amount_local': 'Balance local', 'country': 'Market',
                                  'positive_date': 'Booked on', 'decision_status': 'Outcome',
                                  'amount_eur': 'Balance EUR'},
                   'manual_inputs': {key: 0 for key in load_nordics_rules()['manual_cells']},
                   'fx_rates': {'SEK': 0.1, 'DKK': 0.1, 'NOK': 0.1}}
        report = process_file(path, folder='base', options=options)
        reader = report['source']['base_reader']
        self.assertEqual(reader['header_row'], 7)
        self.assertEqual(reader['logical_columns']['amount_eur']['letter'], 'E')
        self.assertEqual(self.value(report, 'KPI_1', 'B14'), 10)
        self.assertEqual(self.value(report, 'KPI_3', 'D11'), 10)
        self.assertEqual(self.value(report, 'DEN_KPI_1', 'B14'), 100)
        self.assertEqual(len(report['additional_reports']), 3)

    def test_reported_formulas_use_their_saved_cache_without_recalculation(self):
        path = self.direct_file(modifications={'KPI_1!B13': {
            'value': 777, 'status': 'reported', 'source_formula': '=1+1'}})
        report = process_file(path, folder='non_base', options=PARAMETERS)
        self.assertEqual(self.value(report, 'KPI_1', 'B13'), 777)
        self.assertEqual(report['source_sheets']['KPI_1']['cells']['B13']['source_formula'], '=1+1')
        self.assertIn('FORMULA_CACHE_FRESHNESS_UNKNOWN', {i['code'] for i in report['quality']['issues']})

    def test_direct_missing_cache_and_excel_error_remain_null_and_flagged(self):
        path = self.direct_file(modifications={
            'KPI_3!C6': {'value': None, 'status': 'unavailable', 'source_formula': '=1+2', 'reason': 'missing_formula_cache'},
            'KPI_3!D6': {'value': None, 'status': 'error', 'source_formula': '=1/0', 'excel_error': '#DIV/0!'},
        })
        report = process_file(path, folder='non_base', options=PARAMETERS)
        self.assertEqual(report['quality']['status'], 'partial')
        self.assertEqual(set(report['quality']['unavailable_cells']), {'KPI_3!C6', 'KPI_3!D6'})
        self.assertIsNone(self.value(report, 'KPI_3', 'C6'))
        self.assertEqual(report['source_sheets']['KPI_3']['cells']['D6']['excel_error'], '#DIV/0!')

    def test_hybrid_recalculates_base_kpis_but_preserves_independent_kpi3(self):
        path = self.input / 'base/Austria.xlsx'
        full_fixture(path, RECORDS, profile='austria', changes={'KPI_3!C11': 99, 'KPI_3!D11': 42.5})
        # The synthetic fixture deliberately omits the original workbook's
        # styles/merges, so compile its actual formulas instead of claiming
        # conformance to the complete audited presentation profile.
        report = process_file(path, folder='base', options={**PARAMETERS, 'profile': 'auto'})
        self.assertEqual(report['source']['mode'], 'hybrid')
        self.assertEqual(self.value(report, 'KPI_1', 'B13'), 550)
        self.assertEqual(self.value(report, 'KPI_3', 'C11'), 99)
        self.assertEqual(self.value(report, 'KPI_3', 'D11'), 42.5)
        self.assertEqual(report['source']['sheet_methods']['KPI_3'], 'reported_cells')
        self.assertEqual(report['source']['sheet_methods']['KPI_2'], 'Base_calculation')

    def test_wrong_folder_and_unused_base_are_rejected(self):
        path = self.input / 'base/Linked.xlsx'
        full_fixture(path, RECORDS, profile='france')
        with self.assertRaisesRegex(ConfigurationError, 'put this workbook in base'):
            process_file(path, folder='non_base', options=PARAMETERS)
        independent = self.direct_file(unused_base=True)
        with self.assertRaisesRegex(ConfigurationError, 'do not depend on Base'):
            process_file(independent, folder='base', options={**PARAMETERS, 'profile': 'belgium'})
        reported = process_file(independent, folder='non_base', options=PARAMETERS)
        self.assertFalse(reported['source']['base_records_read'])
        with self.assertRaisesRegex(ConfigurationError, 'Base worksheet'):
            process_file(self.direct_file('non_base/NoBase.xlsx'), folder='base', options=PARAMETERS)

    def test_base_only_in_non_base_is_rejected_instead_of_empty_report(self):
        with self.assertRaisesRegex(ConfigurationError, 'base|Base'):
            process_file(self.base_file(), folder='non_base', options=PARAMETERS)

    def test_base_only_requires_named_profile_and_explicit_parameters(self):
        path = self.base_file()
        with self.assertRaisesRegex(ConfigurationError, 'explicit audited profile'):
            process_file(path, folder='base', options=PARAMETERS)
        with self.assertRaisesRegex(ConfigurationError, 'Missing explicit reporting parameters'):
            process_file(path, folder='base', options={'profile': 'belgium', 'workbook_parameters': True})

    def test_direct_workbook_metadata_requires_opt_in_and_explicit_amount_unit(self):
        path = self.direct_file()
        with self.assertRaisesRegex(ConfigurationError, 'Missing explicit reporting parameters'):
            process_file(path, folder='non_base', options={'amount_unit': 'units'})
        report = process_file(path, folder='non_base', options={'amount_unit': 'units', 'workbook_parameters': True})
        self.assertEqual(report['entity'], 'Example')
        self.assertEqual(report['currency'], 'EUR')
        self.assertEqual(report['source']['parameter_sources']['reporting_date'], 'KPI_1!G4')
        with self.assertRaisesRegex(ConfigurationError, 'amount_unit'):
            process_file(path, folder='non_base', options={'workbook_parameters': True})

    def test_source_reporting_date_and_currency_conflicts_are_rejected(self):
        path = self.direct_file()
        for options, match in [({**PARAMETERS, 'currency': 'GBP'}, 'currency conflict'),
                               ({**PARAMETERS, 'reporting_date': '2026-09-30'}, 'reporting_date conflict')]:
            with self.subTest(match=match), self.assertRaisesRegex(ConfigurationError, match):
                process_file(path, folder='non_base', options=options)

    def test_missing_manual_values_are_not_zero_and_explicit_zero_resolves_them(self):
        path = self.base_file()
        options = {**PARAMETERS, 'profile': 'belgium'}
        missing = process_file(path, folder='base', options=options)
        g34 = process_file(path, folder='base', options={**options, 'manual_inputs': {'KPI_2!G34': 0}})
        complete = process_file(path, folder='base', options={**options, 'manual_inputs': MANUAL})
        self.assertIsNone(self.value(missing, 'KPI_2', 'G34'))
        self.assertEqual(self.value(g34, 'KPI_2', 'G34'), 0)
        self.assertEqual(len(missing['quality']['unavailable_cells']), 15)
        self.assertEqual(len(g34['quality']['unavailable_cells']), 6)
        self.assertEqual(complete['quality']['unavailable_cells'], [])
        self.assertEqual(complete['quality']['status'], 'complete')

    def test_workbook_literal_manual_values_require_explicit_opt_in(self):
        path = self.input / 'base/France.xlsx'
        full_fixture(path, RECORDS, profile='france')
        options = {**PARAMETERS, 'profile': 'auto'}
        missing = process_file(path, folder='base', options=options)
        supplied = process_file(path, folder='base', options={**options, 'workbook_manual_inputs': True})
        self.assertIsNone(self.value(missing, 'KPI_2', 'C20'))
        self.assertEqual(self.value(supplied, 'KPI_2', 'C20'), 0)
        self.assertEqual(supplied['source']['manual_input_sources']['KPI_2!C20'], 'KPI_2!C20 (reported literal input)')

    def test_corrupt_workbook_is_isolated_and_valid_reports_are_saved(self):
        self.base_file(); self.direct_file()
        (self.input / 'non_base/Corrupt.xlsx').write_bytes(b'broken workbook')
        self.config()
        result = self.run_folder(require_complete=True)
        self.assertEqual(result['exit_code'], 2)
        self.assertEqual(result['summary']['processed'], 2)
        self.assertEqual(result['summary']['errors'], 1)
        report = json.loads((self.output / 'reports.json').read_text())
        self.assertEqual(len(report['reports']), 2)
        self.assertEqual(report['errors'][0]['relative_input'], 'non_base/Corrupt.xlsx')
        self.assertTrue((self.output / 'manifest.json').is_file())

    def test_strict_partial_returns_three_after_saving_json(self):
        self.base_file(); self.config()
        result = self.run_folder(require_complete=True)
        self.assertEqual(result['exit_code'], 3)
        self.assertEqual(result['summary']['partial'], 1)
        payload = json.loads((self.output / 'reports.json').read_text())
        self.assertEqual(len(payload['reports'][0]['quality']['unavailable_cells']), 15)
        self.assertEqual(json.loads((self.output / 'manifest.json').read_text())['exit_code'], 3)

    def test_existing_outputs_are_guarded_and_overwrite_is_explicit(self):
        self.direct_file(); self.config()
        self.run_folder()
        original = (self.output / 'reports.json').read_bytes()
        with self.assertRaises(FileExistsError): self.run_folder()
        self.assertEqual((self.output / 'reports.json').read_bytes(), original)
        self.assertEqual(self.run_folder(overwrite=True)['exit_code'], 0)

    def test_output_inside_input_is_rejected(self):
        self.direct_file(); self.config()
        with self.assertRaisesRegex(ConfigurationError, 'outside the input'):
            run_folder(self.input, output_directory=self.input / 'output')
        self.assertFalse((self.input / 'output').exists())

    def test_unknown_configuration_keys_fail_before_processing(self):
        self.direct_file()
        self.config(extra={'defualts': {}})
        with self.assertRaisesRegex(ConfigurationError, 'Unknown top-level'): self.run_folder()
        self.config(defaults={**PARAMETERS, 'unsupported': 1})
        with self.assertRaisesRegex(ConfigurationError, 'Unknown configuration'): self.run_folder()
        self.config(files={'non_base/Reported.xlsx': {'unsupported': 1}})
        with self.assertRaisesRegex(ConfigurationError, 'Unknown configuration'): self.run_folder()

    def test_unused_file_override_typo_rejected_but_expected_absence_is_reported(self):
        self.direct_file()
        self.config(files={'non_base/Typo.xlsx': {'currency': 'GBP'}})
        with self.assertRaisesRegex(ConfigurationError, 'config|match|unused|Unused'):
            self.run_folder()
        self.config(files={'base/PORTUGAL.xlsx': {'profile': 'auto'}}, expected=['base/PORTUGAL.xlsx'])
        result = self.run_folder()
        self.assertEqual(result['exit_code'], 0)
        payload = json.loads((self.output / 'reports.json').read_text())
        self.assertEqual(payload['expected_but_not_supplied'], ['base/PORTUGAL.xlsx'])

    def test_individual_filename_collision_is_rejected_even_with_overwrite(self):
        self.direct_file('non_base/Same.xlsx'); self.direct_file('non_base/Same.xlsm'); self.config()
        with self.assertRaisesRegex(ConfigurationError, 'collision|Collision|same|Same'):
            self.run_folder(individual_files=True, overwrite=True)
        self.assertFalse((self.output / 'reports.json').exists())

    def test_parallel_cli_has_picklable_workers_and_keeps_nested_paths(self):
        self.base_file('base/Nested/Example.xlsx'); self.direct_file('non_base/Example.xlsx'); self.config()
        # Force the spawn model used on Windows even when tests run on Linux.
        # Workers import the production module instead of inheriting test state.
        launcher = ('import multiprocessing\nfrom positive_balance_kpi.mixed import main\n'
                    'if __name__ == "__main__":\n'
                    '    multiprocessing.set_start_method("spawn", force=True)\n'
                    '    raise SystemExit(main())\n')
        command = [sys.executable, '-c', launcher, str(self.input),
                   '--output-dir', str(self.output), '--jobs', '2', '--individual-files']
        result = subprocess.run(command, cwd=PACKAGE_ROOT, capture_output=True, text=True, timeout=60)
        self.assertEqual(result.returncode, 0, result.stdout + '\n' + result.stderr)
        payload = json.loads((self.output / 'reports.json').read_text())
        self.assertEqual(payload['summary']['processed'], 2)
        self.assertEqual(payload['summary']['errors'], 0)
        self.assertTrue((self.output / 'files/base/Nested/Example.json').is_file())
        self.assertTrue((self.output / 'files/non_base/Example.json').is_file())
        self.assertEqual({r['source']['relative_path'] for r in payload['reports']},
                         {'base/Nested/Example.xlsx', 'non_base/Example.xlsx'})


if __name__ == '__main__':
    unittest.main()
