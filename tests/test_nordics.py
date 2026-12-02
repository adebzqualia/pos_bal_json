"""Independent controls for the audited Nordics Base-only reporting variant."""
from datetime import datetime
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from positive_balance_kpi.nordics import calculate_nordics, load_nordics_rules
from positive_balance_kpi.reader import BaseDataError
from test_reader import write_fixture

PARAMS = {'reporting_date': '2026-06-30', 'country': 'Nordics',
          'currency': 'EUR', 'amount_unit': 'units'}
RATES = {'SEK': '0.1', 'DKK': '0.1', 'NOK': '0.1'}
MANUAL = {key: 0 for key in load_nordics_rules()['manual_cells']}
HEADERS = {'amount_eur': 'Amount in euro', 'positive_date': 'Date of positive balance',
           'decision_status': 'Decision status', 'country': 'Country',
           'amount_local': 'Amount in local currency'}
COLUMNS = dict(zip(HEADERS, ['B', 'C', 'E', 'F', 'G']))


def fixture(path, records, *, header_row=4, columns=None, date1904=False, text_dates=False):
    from openpyxl.utils.cell import column_index_from_string, coordinate_from_string
    from openpyxl.utils.datetime import to_excel, CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900
    from positive_balance_kpi.reader import parse_date
    def ordered(cells):
        return dict(sorted(cells.items(), key=lambda item: column_index_from_string(coordinate_from_string(item[0])[0])))
    columns = columns or COLUMNS
    rows = [(header_row, ordered({columns[field] + str(header_row): header for field, header in HEADERS.items()}))]
    for number, eur, local, when, status, country in records:
        raw = {'amount_eur': eur, 'amount_local': local, 'positive_date': when,
               'decision_status': status, 'country': country}
        cells = {}
        for field, value in raw.items():
            # Most tests are about native Excel-date behavior. Write numeric
            # date values for those fixtures, with a separate explicit mode
            # for testing that date-like stored text is never normalized.
            if field == 'positive_date' and not text_dates and isinstance(value, (str, datetime)) and value != '':
                value = ('n', str(to_excel(parse_date(value), CALENDAR_MAC_1904 if date1904 else CALENDAR_WINDOWS_1900)))
            if isinstance(value, (int, float)):
                value = ('n', str(value))
            cells[columns[field] + str(number)] = value
        rows.append((number, ordered(cells)))
    write_fixture(path, rows, date1904=date1904)


def cell(report, sheet, address):
    return report['sheets'][sheet]['cells'][address]


def value(report, sheet, address):
    return cell(report, sheet, address)['value']


class NordicsTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.path = Path(self.temp.name) / 'Nordics_Base_only.xlsx'

    def tearDown(self):
        self.temp.cleanup()

    def run_report(self, records, **kwargs):
        fixture(self.path, records)
        return calculate_nordics(self.path, PARAMS, manual_inputs=MANUAL,
                                 fx_rates=RATES, **kwargs)

    def test_four_scopes_local_and_eur_sections_are_computed_from_base(self):
        report = self.run_report([
            (5, 1, 10, '2026-06-01', '', 'Denmark'),
            (6, 2, 20, '2026-06-01', '', 'Sweden'),
            (7, 3, 30, '2026-06-01', 'Refund_C', 'Norway'),
            (8, 4, 40, '2025-03-01', 'CSR', 'Denmark'),
            (9, -1, -10, '2023-07-01', '', 'Norway'),
        ])
        self.assertEqual(len(report['sheets']), 12)
        self.assertEqual(report['source']['sheets_read'], ['Base'])
        self.assertEqual(value(report, 'KPI_1', 'B14'), 9)
        self.assertEqual(value(report, 'KPI_1', 'B23'), 5)
        self.assertEqual(value(report, 'DEN_KPI_1', 'B14'), 50)
        self.assertEqual(value(report, 'DEN_KPI_1', 'B33'), 5)
        self.assertEqual(value(report, 'SWE_KPI_1', 'B14'), 20)
        self.assertEqual(value(report, 'NOR_KPI_1', 'B14'), 20)
        self.assertEqual(value(report, 'KPI_2', 'B12'), 7)
        self.assertEqual(value(report, 'KPI_2', 'B16'), 4)
        self.assertEqual(value(report, 'KPI_3', 'D11'), 2)
        self.assertEqual(value(report, 'KPI_3', 'C11'), 3)
        self.assertEqual(cell(report, 'DEN_KPI_1', 'B14')['unit']['currency'], 'DKK')
        self.assertEqual(cell(report, 'DEN_KPI_1', 'B33')['unit']['currency'], 'EUR')
        self.assertEqual(report['source']['statistics']['local_amount_sums_by_country'],
                         {'denmark': 50, 'sweden': 20, 'norway': 20})

    def test_missing_manual_values_do_not_copy_reference_zeros(self):
        fixture(self.path, [(5, 10, 100, '2026-06-01', '', 'Denmark')])
        report = calculate_nordics(self.path, PARAMS, fx_rates=RATES)
        for key in MANUAL:
            sheet, address = key.split('!')
            self.assertIsNone(value(report, sheet, address), key)
            self.assertEqual(cell(report, sheet, address)['status'], 'unavailable')
        self.assertIsNone(value(report, 'KPI_2', 'B38'))
        self.assertEqual(value(report, 'KPI_1', 'B14'), 10)
        self.assertEqual(value(report, 'KPI_3', 'D11'), 10)
        self.assertEqual(value(report, 'DEN_KPI_3', 'D11'), 100)
        self.assertTrue(set(MANUAL).issubset(report['completeness']['missing_inputs']))

    def test_fx_is_explicit_and_lazy_if_does_not_require_other_countries_rate(self):
        fixture(self.path, [(5, 1, 10, '2026-06-01', '', 'Denmark'),
                            (6, 2, 20, '2026-06-01', '', 'Norway')])
        report = calculate_nordics(self.path, PARAMS, manual_inputs=MANUAL,
                                   fx_rates={'DKK': '0.1'})
        self.assertEqual(value(report, 'DEN_KPI_3', 'D11'), 10)
        self.assertIsNone(value(report, 'NOR_KPI_3', 'D11'))
        self.assertEqual(value(report, 'NOR_KPI_3', 'D23'), 20)
        self.assertEqual(value(report, 'KPI_3', 'D11'), 3)
        self.assertEqual(set(report['completeness']['missing_inputs']),
                         {'fx_rates.SEK@2026-06-30', 'fx_rates.NOK@2026-06-30'})

    def test_explicit_nonzero_manual_refund_changes_only_its_dependency_chain(self):
        fixture(self.path, [(5, 100, 1000, '2026-02-01', '', 'Denmark')])
        report = calculate_nordics(self.path, PARAMS,
                                   manual_inputs={**MANUAL, 'KPI_2!G42': '7,50'},
                                   fx_rates=RATES)
        self.assertEqual(value(report, 'KPI_2', 'G42'), 7.5)
        self.assertEqual(value(report, 'KPI_2', 'B38'), 7.5)
        self.assertEqual(value(report, 'KPI_2', 'B54'), 92.5)
        self.assertEqual(value(report, 'DEN_KPI_2', 'G42'), 0)
        self.assertEqual(value(report, 'KPI_3', 'D11'), 100)

    def test_local_count_bands_preserve_overlap_and_gap_at_exact_fx_boundaries(self):
        report = self.run_report([(5, 1, 10, '2026-06-01', '', 'Denmark'),
                                  (6, 1000, 10000, '2026-06-01', '', 'Denmark')])
        self.assertEqual(value(report, 'DEN_KPI_3', 'C6'), 1)
        self.assertEqual(value(report, 'DEN_KPI_3', 'C7'), 1)
        self.assertEqual(value(report, 'DEN_KPI_3', 'C9'), 0)
        self.assertEqual(value(report, 'DEN_KPI_3', 'C10'), 0)
        self.assertEqual(value(report, 'DEN_KPI_3', 'D6'), 10)
        self.assertEqual(value(report, 'DEN_KPI_3', 'D7'), 0)
        self.assertEqual(value(report, 'DEN_KPI_3', 'D9'), 10000)
        self.assertIn('NORDICS_LOCAL_BAND_BOUNDARY_DIFFERENCES', {i['code'] for i in report['issues']})

    def test_blank_only_population_includes_nonpositive_amounts_and_excludes_refund_a(self):
        report = self.run_report([(5, -2, -20, '2026-06-01', '', 'Denmark'),
                                  (6, 0, 0, '2026-06-01', '', 'Denmark'),
                                  (7, 1, 10, '2026-06-01', 'Refund_A', 'Denmark')])
        self.assertEqual(value(report, 'KPI_3', 'C6'), 2)
        self.assertEqual(value(report, 'KPI_3', 'D6'), -2)
        self.assertEqual(value(report, 'KPI_2', 'B14'), 1)
        self.assertEqual(value(report, 'DEN_KPI_3', 'D11'), -20)

    def test_february_authority_formula_repeats_march_exactly_as_reference(self):
        report = self.run_report([(5, 2, 20, '2026-02-01', 'Refund_A', 'Denmark'),
                                  (6, 3, 30, '2026-03-01', 'Refund_A', 'Denmark')])
        self.assertEqual(value(report, 'DEN_KPI_2', 'G42'), 30)
        self.assertEqual(value(report, 'DEN_KPI_2', 'F42'), 30)
        self.assertEqual(value(report, 'KPI_2', 'G42'), 0)
        self.assertIn('NORDICS_FEBRUARY_REFUND_USES_MARCH', {i['code'] for i in report['issues']})

    def test_fixed_source_range_excludes_appended_row_only_where_original_is_bounded(self):
        report = self.run_report([(5, 1, 10, '2026-06-01', '', 'Denmark'),
                                  (16639, 2, 20, '2026-06-01', '', 'Denmark')])
        self.assertEqual(value(report, 'KPI_1', 'B14'), 1)
        self.assertEqual(value(report, 'KPI_1', 'B13'), 3)
        self.assertEqual(value(report, 'KPI_1', 'B23'), 2)
        self.assertEqual(value(report, 'DEN_KPI_1', 'B14'), 10)
        self.assertEqual(value(report, 'DEN_KPI_1', 'B23'), 1)
        self.assertEqual(value(report, 'KPI_3', 'D11'), 3)
        self.assertEqual(report['source']['statistics']['outside_fixed_range_records'], 1)
        self.assertIn('NORDICS_FIXED_RANGE_EXCLUDES_ROWS', {i['code'] for i in report['issues']})

    def test_header_reordering_french_numbers_case_and_whitespace(self):
        columns = {'amount_eur': 'G', 'positive_date': 'B', 'decision_status': 'H',
                   'country': 'C', 'amount_local': 'F'}
        fixture(self.path, [(9, '1\u202f234,56', '12 345,60', '30/06/2026', 'refund_c', 'DENMARK'),
                            (12, '2,5', '25', '30/06/2026', '', 'Denmark ')],
                header_row=7, columns=columns)
        report = calculate_nordics(self.path, PARAMS, manual_inputs=MANUAL, fx_rates=RATES)
        self.assertEqual(report['source']['reader']['header_row'], 7)
        self.assertEqual(value(report, 'KPI_1', 'B14'), 1237.06)
        self.assertEqual(value(report, 'DEN_KPI_1', 'B14'), 12345.6)
        self.assertEqual(value(report, 'DEN_KPI_2', 'B13'), 12345.6)
        self.assertEqual(value(report, 'DEN_KPI_3', 'C23'), 0)
        self.assertIn('NORDICS_UNRECOGNIZED_COUNTRIES', {i['code'] for i in report['issues']})

    def test_date_error_and_blank_amount_are_not_silently_removed(self):
        report = self.run_report([(5, 4, 40, ('e', '#VALUE!'), '', 'Denmark'),
                                  (6, None, None, '2026-06-01', '', 'Denmark')])
        self.assertEqual(value(report, 'KPI_1', 'B14'), 4)
        self.assertEqual(value(report, 'KPI_1', 'B23'), 1)
        self.assertEqual(value(report, 'KPI_3', 'C11'), 1)
        self.assertEqual(value(report, 'KPI_3', 'D11'), 4)
        self.assertEqual(value(report, 'KPI_3', 'C23'), 1)
        self.assertEqual(value(report, 'KPI_3', 'D23'), 0)
        self.assertEqual(report['source']['statistics']['error_positive_dates'], 1)
        self.assertIn('NORDICS_BLANK_AMOUNTS', {i['code'] for i in report['issues']})

    def test_stored_text_dates_remain_excluded_while_numeric_dates_match(self):
        from openpyxl.utils.datetime import to_excel
        serial = to_excel(datetime(2026, 6, 1))
        fixture(self.path, [(5, 10, 100, '2026-06-01', '', 'Denmark'),
                            (6, 20, 200, ('n', str(serial)), '', 'Denmark'),
                            (7, 30, 300, '01/06/2026', '', 'Denmark'),
                            (8, 40, 400, str(int(serial)), '', 'Denmark')], text_dates=True)
        report = calculate_nordics(self.path, PARAMS, manual_inputs=MANUAL, fx_rates=RATES)
        self.assertEqual(value(report, 'KPI_1', 'B14'), 100)
        self.assertEqual(value(report, 'KPI_1', 'B23'), 1)
        self.assertEqual(value(report, 'KPI_1', 'B13'), 20)
        self.assertEqual(value(report, 'KPI_2', 'C35'), 20)
        self.assertEqual(value(report, 'KPI_3', 'C11'), 4)
        self.assertEqual(value(report, 'KPI_3', 'D11'), 100)
        self.assertEqual(value(report, 'KPI_3', 'C23'), 1)
        self.assertEqual(value(report, 'KPI_3', 'D23'), 20)
        self.assertEqual(report['source']['statistics']['text_positive_dates'], 3)
        self.assertEqual(report['source']['statistics']['valid_positive_dates'], 1)
        issue = next(i for i in report['issues'] if i['code'] == 'NORDICS_TEXT_DATES_EXCLUDED')
        self.assertEqual(issue['count'], 3)
        self.assertEqual(set(issue['examples']), {'2026-06-01', '01/06/2026', str(int(serial))})
        self.assertNotIn('rows', issue)

    def test_input_formula_rejected_even_with_cached_number(self):
        fixture(self.path, [(5, ('f', 'KPI_1!B14'), 10, '2026-06-01', '', 'Denmark')])
        with self.assertRaisesRegex(BaseDataError, 'Formula inputs'):
            calculate_nordics(self.path, PARAMS, manual_inputs=MANUAL, fx_rates=RATES)

    def test_norway_eur_section_preserves_local_source_column_and_labels_unit_conflict(self):
        report = self.run_report([(5, 1, 10, '2023-01-01', '', 'Norway')])
        self.assertEqual(value(report, 'NOR_KPI_1', 'B29'), 10)
        unit = cell(report, 'NOR_KPI_1', 'B29')['unit']
        self.assertEqual(unit['currency'], 'NOK')
        self.assertEqual(unit['declared_section_currency'], 'EUR')
        self.assertTrue(unit['source_currency_conflict'])
        self.assertEqual(value(report, 'NOR_KPI_1', 'B33'), 1)

    def test_january_first_overlap_and_year_end_count_amount_difference(self):
        report = self.run_report([(5, 1, 10, '2025-01-01', '', 'Norway'),
                                  (6, 2, 20, '2026-12-31', '', 'Norway')])
        self.assertEqual(value(report, 'NOR_KPI_1', 'B20'), 1)
        self.assertEqual(value(report, 'NOR_KPI_1', 'B21'), 1)
        self.assertEqual(value(report, 'KPI_3', 'C20'), 1)
        self.assertEqual(value(report, 'KPI_3', 'D20'), 0)
        self.assertEqual(value(report, 'KPI_3', 'C22'), 1)
        self.assertEqual(value(report, 'KPI_3', 'D22'), 0)
        self.assertEqual(value(report, 'NOR_KPI_3', 'C22'), 0)
        self.assertEqual(value(report, 'KPI_3', 'C23'), 3)

    def test_midnight_date_comparison_retains_last_day_time(self):
        report = self.run_report([(5, 1, 10, '2026-06-30T12:00:00', '', 'Denmark')])
        self.assertEqual(value(report, 'KPI_2', 'C35'), 0)
        self.assertEqual(value(report, 'KPI_2', 'C36'), 1)
        self.assertEqual(value(report, 'KPI_2', 'C39'), 1)
        self.assertIn('NORDICS_TIMESTAMP_BOUNDARIES', {i['code'] for i in report['issues']})

    def test_required_metadata_and_invalid_rates_are_rejected(self):
        fixture(self.path, [(5, 1, 10, '2026-06-01', '', 'Denmark')])
        with self.assertRaisesRegex(ValueError, 'reporting_date'):
            calculate_nordics(self.path, {})
        with self.assertRaisesRegex(ValueError, 'positive'):
            calculate_nordics(self.path, PARAMS, fx_rates={'DKK': 0})
        with self.assertRaisesRegex(ValueError, 'Unknown Nordics manual'):
            calculate_nordics(self.path, PARAMS, manual_inputs={'KPI_2!G34': 0})
        with self.assertRaisesRegex(ValueError, 'requires currency EUR'):
            calculate_nordics(self.path, {**PARAMS, 'currency': 'GBP'})

    def test_1904_date_epoch_is_normalized_to_actual_calendar(self):
        from openpyxl.utils.datetime import to_excel, CALENDAR_MAC_1904
        serial = to_excel(datetime(2026, 6, 1), CALENDAR_MAC_1904)
        fixture(self.path, [(5, 1, 10, ('n', serial), '', 'Denmark')], date1904=True)
        report = calculate_nordics(self.path, PARAMS, manual_inputs=MANUAL, fx_rates=RATES)
        self.assertEqual(value(report, 'KPI_2', 'C35'), 1)
        self.assertEqual(report['source']['reader']['date_system'], '1904')


if __name__ == '__main__':
    unittest.main()
