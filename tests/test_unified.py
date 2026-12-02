"""Semantic mappings for the common report schema, using synthetic KPI cells."""
from __future__ import annotations

from copy import deepcopy
import json
import unittest

from positive_balance_kpi.unified import normalize_report, SECTION_NAMES


PARAMETERS = {'country': 'Example', 'currency': 'EUR', 'reporting_date': '2026-06-30',
              'stock_year': 2026, 'amount_unit': 'units'}
EXTRA_CATEGORIES = ['CSR', 'reversed payment', 'Interests', 'Fees', 'Recoveries',
                    'Internal transfer', 'Insurance premium', 'Correction']


def raw(value, **extra):
    return {'value': value, 'status': 'reported', 'source_literal': value,
            'number_format': 'General', **extra}


def make_sheet(values, *, merges=()):
    return {'cells': {address: raw(value) for address, value in values.items()},
            'merged_ranges': list(merges), 'state': 'visible'}


def example_sheets(*, vintages=('<2025', 2025, 2026), six_bands=False,
                   extra_categories=False, currency='EUR', entity='Example', eur_table=False):
    stock = {'A7': 'Evolution of Stock in EUR', 'B4': entity, 'B5': currency,
             'G4': '2026-06-30T00:00:00', 'A9': 'Vintage', 'B9': 'Total'}
    stock_headers = [(9, 7, False), (10 + len(vintages) + 4, 10 + len(vintages) + 2, True)]
    if eur_table:
        header = stock_headers[-1][0] + len(vintages) + 5
        stock_headers.append((header, header - 2, False))
    for index, (header, title, count) in enumerate(stock_headers):
        stock[f'A{title}'] = 'Evolution of Stock in number' if count else ('Evolution of Stock in EUR' if index == 2 else 'Evolution of Stock in local currency')
        stock[f'A{header}'] = 'Vintage'; stock[f'B{header}'] = 'Total'
        for month, col in enumerate('CDEFGHIJKLMN', 1): stock[f'{col}{header}'] = str(month)
        for offset, label in enumerate([*vintages, 'Total'], 1):
            row = header + offset
            stock[f'A{row}'] = label
            stock[f'B{row}'] = 100 * index + offset * 11
            if label == 2026:
                for month, col in enumerate('CDEFGH', 1): stock[f'{col}{row}'] = month * (1 if count else 10)
    efficiency = {'A7': 'Efficiency on stock', 'B10': 'Total'}
    for col, vintage in zip('CDEFGHIJK', vintages): efficiency[col + '10'] = vintage
    labels = [(11, 'Total amount of Credit balances (1)'), (12, 'Contracts processed : (2)'),
              (13, 'With client refund:'), (14, 'With public authorities refund:'), (15, 'Without refund:')]
    if extra_categories:
        labels.extend((16 + index, 'With ' + category + ':') for index, category in enumerate(EXTRA_CATEGORIES))
    shift = 8 if extra_categories else 0
    labels.extend([(16 + shift, 'Efficiency %'), (17 + shift, 'Expected amount to be processed (3)=(1)-(2)'),
                   (18 + shift, '% of stock to be processed')])
    for row, label in labels:
        efficiency[f'A{row}'] = label
        for n, col in enumerate('B' + 'CDEFGHIJK'[:len(vintages)], 1): efficiency[f'{col}{row}'] = row * 100 + n
    efficiency[f'B{20 + shift}'] = 'Reminder Stock to be processed M-1'
    efficiency[f'B{21 + shift}'] = '% of Stock processed during the period:'
    for col in 'CDEFGHIJK'[:len(vintages)]:
        efficiency[f'{col}{20 + shift}'] = 0
        efficiency[f'{col}{21 + shift}'] = 0.25
    title = 23 + shift; header = title + 3
    efficiency[f'A{title}'] = 'Efficiency on flows'
    efficiency[f'B{header}'] = 'Total'
    for month, col in zip(range(6, 0, -1), 'CDEFGH'):
        efficiency[f'{col}{header}'] = f'2026-{month:02}-28T00:00:00'
    flow_labels = [(27, 'Monthly flow in EUR'), (28, 'Monthly flow in nbr'),
                   (30, 'Contracts processed in EUR :'), (31, 'Contracts processed in nbr :'),
                   (32, 'Breakdown contracts processed in EUR :'), (33, 'With client refund:'),
                   (34, 'With public authorities refund:'), (35, 'Without refund:')]
    for row, label in flow_labels:
        row += shift
        efficiency[f'A{row}'] = label
        if 'Breakdown' not in label:
            for n, col in enumerate('BCDEFGH', 1): efficiency[f'{col}{row}'] = row * 100 + n
    if extra_categories:
        for index, category in enumerate(EXTRA_CATEGORIES):
            row = 44 + index
            efficiency[f'A{row}'] = 'With ' + category + ':'
            for n, col in enumerate('BCDEFGH', 1): efficiency[f'{col}{row}'] = row * 100 + n
    tail_shift = shift * 2
    for row, label in [(36, 'Efficiency % in amount'), (37, 'Efficiency % in nbr'),
                       (38, 'New expected credit balance to be processed in EUR'),
                       (39, 'in number of contract :'), (40, '% of stock to be processed')]:
        row += tail_shift
        efficiency[f'A{row}'] = label
        for n, col in enumerate('BCDEFGH', 1): efficiency[f'{col}{row}'] = row * 100 + n
    balances = {'A3': 'POSITIVE BALANCES', 'C4': 'Number of contracts', 'D4': 'Total Amount\n€',
                'A6': 'By step of amount'}
    bands = ['0 - 1 €', '1 - 10 €', '10 - 100 €'] + (['100 - 500 €', '500 - 1 000 €'] if six_bands else ['100 - 1 000 €']) + ['> 1 000 €']
    for row, label in enumerate([*bands, 'Total :'], 6):
        balances[f'B{row}'] = label; balances[f'C{row}'] = row; balances[f'D{row}'] = row + 0.25
    start = 14 if six_bands else 13
    balances[f'A{start}'] = 'By date of Positive balance (1)'
    for row, label in enumerate(['< 2018', *range(2018, 2027), 'Total :'], start):
        balances[f'B{row}'] = label; balances[f'C{row}'] = row; balances[f'D{row}'] = row + 0.75
    return {'KPI_1': make_sheet(stock), 'KPI_2': make_sheet(efficiency), 'KPI_3': make_sheet(balances)}


def section(report, kpi, name):
    return report['kpis'][kpi]['sections'][name]


def row_with(section_data, identifier):
    return next(row for row in section_data['rows'] if row['id'] == identifier)


def romania_sheets():
    values = {'A1': 'Romania', 'C3': '2026-06-30T00:00:00', 'E3': '2025-12-31T00:00:00',
              'C4': 'Number of contracts', 'D4': 'Total Amount €', 'E4': 'Number of contracts', 'F4': 'Total Amount €',
              'A12': 'By step of amount', 'A19': 'By date of Positive balance', 'A26': 'Reported definition',
              'A6': 'By product', 'B6': 'Personal loans', 'C6': 5, 'D6': 50,
              'G20': 'Previous year balance', 'H20': 9, 'G21': 'Regularised', 'H21': 4,
              'G22': 'Remaining', 'H22': 5, 'A28': 'Annual regularisation', 'B29': 2025, 'C29': 4,
              'B30': 2026, 'C30': 5, 'B31': 'Total', 'C31': 9}
    for start, labels in [(12, ['0 - 1 €', '1 - 10 €', '10 - 100 €', '100 - 1 000 €', '> 1 000 €', 'Total :']),
                          (19, [2022, 2023, 2024, 2025, 2026, 'Total :'])]:
        for row, label in enumerate(labels, start):
            values[f'B{row}'] = label
            values[f'C{row}'] = row; values[f'D{row}'] = row + 0.5
            values[f'E{row}'] = row + 100; values[f'F{row}'] = row + 100.5
    return {'Quantitative follow up': make_sheet(values),
            'Project monitoring': make_sheet({'A1': 'Monitoring'}), 'Planning': make_sheet({'A1': 'Planning'})}


class UnifiedTests(unittest.TestCase):
    def report(self, sheets=None, *, parameters=None, mode='non_base'):
        return normalize_report(sheets or example_sheets(), parameters or PARAMETERS,
                                {'file': 'Example.xlsx', 'mode': mode})

    def test_six_section_ids_are_uniform_across_source_modes(self):
        sheets = example_sheets()
        for mode in ('base', 'non_base', 'hybrid'):
            report = self.report(sheets, mode=mode)
            self.assertEqual(set(report['kpis']), set(SECTION_NAMES))
            for key, names in SECTION_NAMES.items():
                self.assertEqual(set(report['kpis'][key]['sections']), set(names))

    def test_all_original_cells_and_text_survive_without_input_mutation(self):
        sheets = example_sheets(); sheets['KPI_2']['cells']['ZZ100'] = raw('  Unmapped extra note  ')
        before = deepcopy(sheets)
        report = self.report(sheets)
        self.assertEqual(report['source_sheets'], before)
        self.assertEqual(sheets, before)
        report['source_sheets']['KPI_2']['cells']['ZZ100']['value'] = 'changed'
        self.assertEqual(sheets, before)

    def test_vintage_comparison_operators_do_not_collide_or_drop_columns(self):
        report = self.report()
        for kpi in report['kpis'].values():
            for sec in kpi['sections'].values():
                self.assertEqual(len([r['id'] for r in sec['rows']]), len({r['id'] for r in sec['rows']}))
                self.assertEqual(len([c['id'] for c in sec['columns']]), len({c['id'] for c in sec['columns']}))
        sec = section(report, 'KPI_2', 'efficiency_by_vintage')
        row = row_with(sec, 'stock_amount')
        cols = {c['source_address']: c['id'] for c in sec['columns']}
        self.assertNotEqual(cols['KPI_2!C10'], cols['KPI_2!D10'])
        self.assertEqual(row['values'][cols['KPI_2!C10']]['value'], 1102)
        self.assertEqual(row['values'][cols['KPI_2!D10']]['value'], 1103)

    def test_remaining_amount_maps_standard_and_expanded_rows(self):
        for expanded, expected_vintage, expected_monthly in [(False, 17, 38), (True, 25, 54)]:
            report = self.report(example_sheets(extra_categories=expanded))
            vintage = row_with(section(report, 'KPI_2', 'efficiency_by_vintage'), 'remaining_amount')
            monthly = row_with(section(report, 'KPI_2', 'efficiency_by_month'), 'remaining_amount')
            self.assertEqual(vintage['values']['total']['source_address'], f'KPI_2!B{expected_vintage}')
            self.assertEqual(monthly['values']['total']['source_address'], f'KPI_2!B{expected_monthly}')
            self.assertEqual(vintage['values']['total']['value'], expected_vintage * 100 + 1)

    def test_germany_six_bands_and_shifted_date_totals(self):
        report = self.report(example_sheets(six_bands=True))
        amounts = section(report, 'KPI_3', 'balances_by_amount')
        dates = section(report, 'KPI_3', 'balances_by_positive_balance_date')
        self.assertEqual(len(amounts['rows']), 7)
        self.assertEqual([r['label'] for r in amounts['rows'][3:5]], ['100 - 500 €', '500 - 1 000 €'])
        self.assertEqual(row_with(amounts, 'total')['values']['amount']['source_address'], 'KPI_3!D12')
        self.assertEqual(dates['rows'][0]['values']['count']['source_address'], 'KPI_3!C14')
        self.assertEqual(row_with(dates, 'total')['values']['amount']['source_address'], 'KPI_3!D24')

    def test_nordics_vintages_categories_child_currencies_and_extra_eur_tables(self):
        kwargs = {'vintages': ('<2024', 2024, 2025, 2026), 'extra_categories': True}
        sheets = example_sheets(**kwargs, entity='Nordics')
        for prefix, entity, currency in [('DEN_', 'Denmark', 'DKK'), ('SWE_', 'Sweden', 'SEK'), ('NOR_', 'Norway', 'NOK')]:
            sheets.update({prefix + key: value for key, value in example_sheets(**kwargs, entity=entity, currency=currency, eur_table=True).items()})
        report = self.report(sheets)
        self.assertEqual(len(section(report, 'KPI_1', 'stock_amount')['rows']), 5)
        self.assertEqual(len(section(report, 'KPI_2', 'efficiency_by_vintage')['columns']), 5)
        for sid in SECTION_NAMES['KPI_2']:
            self.assertEqual(sum(r['id'].startswith('additional_') for r in section(report, 'KPI_2', sid)['rows']), 8)
        self.assertEqual({r['entity']: r['currency'] for r in report['additional_reports']}, {'Denmark': 'DKK', 'Sweden': 'SEK', 'Norway': 'NOK'})
        for child in report['additional_reports']:
            self.assertEqual(child['additional_sections'][0]['unit']['currency'], 'EUR')
            self.assertEqual(child['additional_sections'][0]['id'], 'stock_amount_eur')
            self.assertEqual(len(child['additional_sections'][0]['rows']), 5)

    def test_future_month_blanks_and_merged_zero_are_not_spread(self):
        sheets = example_sheets()
        sheets['KPI_1']['cells']['C13'] = raw(0)
        sheets['KPI_1']['merged_ranges'] = ['C13:N13']
        report = self.report(sheets)
        sec = section(report, 'KPI_1', 'stock_amount')
        current = next(r for r in sec['rows'] if r['label'] == 2026)
        self.assertEqual(current['values']['month_07']['status'], 'not_reported')
        total = row_with(sec, 'total')
        self.assertEqual(total['values']['month_01']['value'], 0)
        self.assertTrue(total['values']['month_01']['merged_span_value'])
        self.assertEqual(total['values']['month_02']['status'], 'not_reported')

    def test_italy_supplementary_tables_are_retained_separately(self):
        sheets = example_sheets(); cells = sheets['KPI_2']['cells']
        cells['L22'] = raw('Historical month'); cells['AF37'] = raw(77)
        cells['Y16'] = raw('Historical balance'); cells['AF19'] = raw(88)
        report = self.report(sheets)
        extras = {item['source_range']: item for item in report['additional_sections']}
        self.assertEqual(set(extras), {'L22:AF37', 'Y16:AF19'})
        self.assertEqual(extras['L22:AF37']['rows'][-1]['values']['AF']['value'], 77)
        self.assertEqual(extras['Y16:AF19']['rows'][-1]['values']['AF']['value'], 88)

    def test_non_eur_currency_preserves_values_labels_and_flags_conflict(self):
        sheets = example_sheets(currency='ZAR', entity='South Africa')
        report = self.report(sheets)
        total = row_with(section(report, 'KPI_3', 'balances_by_amount'), 'total')['values']['amount']
        self.assertEqual(report['currency'], 'ZAR')
        self.assertEqual(total['unit'], {'kind': 'amount', 'currency': 'ZAR', 'scale': 1})
        self.assertEqual(total['value'], 11.25)
        self.assertEqual(report['source_sheets']['KPI_3']['cells']['D4']['value'], 'Total Amount\n€')
        self.assertIn('SOURCE_CURRENCY_LABELS_DIFFER', {i['code'] for i in report['quality']['issues']})

    def test_austria_dash_placeholders_remain_absent_and_manual_totals_differ(self):
        sheets = example_sheets(); cells = sheets['KPI_3']['cells']
        cells['C13'] = raw(' -'); cells['D13'] = raw(' -')
        cells['D11'] = raw(11992); cells['D23'] = raw(11992.29)
        report = self.report(sheets)
        dates = section(report, 'KPI_3', 'balances_by_positive_balance_date')
        metric = dates['rows'][0]['values']['count']
        self.assertEqual((metric['value'], metric['status'], metric['original_text']), (None, 'not_reported', ' -'))
        self.assertEqual(row_with(section(report, 'KPI_3', 'balances_by_amount'), 'total')['values']['amount']['value'], 11992)
        self.assertEqual(row_with(dates, 'total')['values']['amount']['value'], 11992.29)

    def test_romania_maps_current_prior_and_keeps_other_kpis_not_reported(self):
        report = self.report(romania_sheets())
        self.assertEqual(report['reporting_date'], '2026-06-30T00:00:00')
        prior = report['additional_reports'][0]
        self.assertEqual(prior['reporting_date'], '2025-12-31T00:00:00')
        for data in [report, prior]:
            self.assertEqual(data['kpis']['KPI_1']['status'], 'not_reported')
            self.assertEqual(data['kpis']['KPI_2']['status'], 'not_reported')
            self.assertEqual(set(data['kpis']['KPI_3']['sections']), set(SECTION_NAMES['KPI_3']))
            self.assertEqual(len(data['additional_sections']), 3)
        current_total = row_with(section(report, 'KPI_3', 'balances_by_amount'), 'total')['values']['amount']
        prior_total = row_with(section(prior, 'KPI_3', 'balances_by_amount'), 'total')['values']['amount']
        self.assertEqual((current_total['value'], prior_total['value']), (17.5, 117.5))
        self.assertEqual((current_total['source_address'], prior_total['source_address']), ('Quantitative follow up!D17', 'Quantitative follow up!F17'))

    def test_romania_missing_cache_marks_kpi_partial(self):
        sheets = romania_sheets()
        sheets['Quantitative follow up']['cells']['D17'] = raw(None, status='unavailable', reason='missing_formula_cache', source_formula='=SUM(D12:D16)')
        report = self.report(sheets)
        self.assertEqual(section(report, 'KPI_3', 'balances_by_amount')['status'], 'partial')
        self.assertEqual(report['kpis']['KPI_3']['status'], 'partial')

    def test_missing_cache_excel_error_and_zero_keep_distinct_statuses(self):
        sheets = example_sheets(); cells = sheets['KPI_3']['cells']
        cells['C6'] = raw(None, status='unavailable', reason='missing_formula_cache', source_formula='=1+2')
        cells['D6'] = raw(None, status='error', reason='excel_error', excel_error='#DIV/0!')
        cells['C7'] = raw(0)
        report = self.report(sheets)
        rows = section(report, 'KPI_3', 'balances_by_amount')['rows']
        self.assertEqual(rows[0]['values']['count']['status'], 'unavailable')
        self.assertEqual(rows[0]['values']['amount']['excel_error'], '#DIV/0!')
        self.assertEqual(rows[1]['values']['count']['value'], 0)
        self.assertEqual(report['quality']['status'], 'partial')
        self.assertEqual(set(report['quality']['unavailable_cells']), {'KPI_3!C6', 'KPI_3!D6'})

    def test_french_numeric_amount_and_count_text_preserve_originals(self):
        sheets = example_sheets(); cells = sheets['KPI_3']['cells']
        cells['C6'] = raw('1 234'); cells['D6'] = raw('1\u202f234,56 €')
        report = self.report(sheets)
        values = section(report, 'KPI_3', 'balances_by_amount')['rows'][0]['values']
        self.assertEqual(values['count']['value'], 1234)
        self.assertEqual(values['amount']['value'], 1234.56)
        self.assertEqual(values['amount']['original_text'], '1\u202f234,56 €')
        self.assertEqual(report['source_sheets']['KPI_3']['cells']['D6']['value'], '1\u202f234,56 €')

    def test_percent_text_and_numeric_ratios_have_fraction_and_percentage(self):
        sheets = example_sheets(); cells = sheets['KPI_2']['cells']
        cells['B16'] = raw('25,5 %'); cells['C16'] = raw(0.255, number_format='0%')
        report = self.report(sheets)
        rate = row_with(section(report, 'KPI_2', 'efficiency_by_vintage'), 'processing_amount_rate')
        self.assertEqual(rate['values']['total']['value'], 0.255)
        self.assertEqual(rate['values']['total']['percentage_value'], 25.5)
        numeric = next(v for v in rate['values'].values() if v['source_address'] == 'KPI_2!C16')
        self.assertEqual(numeric['value'], 0.255)
        self.assertEqual(numeric['percentage_value'], 25.5)

    def test_thousands_scale_changes_metadata_without_rescaling_values(self):
        report = self.report(parameters={**PARAMETERS, 'amount_unit': 'thousands'})
        value = row_with(section(report, 'KPI_3', 'balances_by_amount'), 'total')['values']['amount']
        self.assertEqual(value['value'], 11.25)
        self.assertEqual(value['unit']['scale'], 1000)
        self.assertEqual(report['amount_scale'], 1000)

    def test_boolean_is_not_accepted_as_numeric_measure(self):
        sheets = example_sheets(); sheets['KPI_3']['cells']['C6'] = raw(True)
        report = self.report(sheets)
        value = section(report, 'KPI_3', 'balances_by_amount')['rows'][0]['values']['count']
        self.assertEqual(value['value'], None)
        self.assertEqual(value['reason'], 'boolean_in_numeric_measure')
        self.assertEqual(value['status'], 'error')
        self.assertEqual(report['quality']['status'], 'partial')
        self.assertIn('KPI_3!C6', report['quality']['unavailable_cells'])
        json.dumps(report, allow_nan=False)


if __name__ == '__main__':
    unittest.main()
