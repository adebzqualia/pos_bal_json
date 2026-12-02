"""Independent, hand-calculated cases for the audited business-rule boundaries.

These tests intentionally assert the reference's inconsistent outcomes rather
than substituting more natural business rules. The fixture values are small
enough to check directly; expected answers do not evaluate configuration rules.
"""
from datetime import datetime
from decimal import Decimal
import unittest

from positive_balance_kpi.engine import AggregationPlan, Parameters, Resolver, load_rules
from positive_balance_kpi.reader import BaseRecord


def record(amount, when, status="", contract="same-contract", kind=None):
    if isinstance(when, str):
        when = datetime.fromisoformat(when)
    return BaseRecord(1, contract, None if amount is None else Decimal(str(amount)),
                      when, status, positive_date_kind=kind or ("valid" if when else "blank"))


def evaluate(records=(), *, reporting_date="2026-09-30", stock_year=2026, manual=None):
    parameters = Parameters(datetime.fromisoformat(reporting_date), "EUR", "Belgium", stock_year, "units")
    resolver = Resolver(load_rules(), parameters, manual)
    plan = AggregationPlan(resolver)
    for item in records:
        plan.add(item)
    plan.finish()
    resolver.plan = plan
    return resolver, plan


class EngineRulesTests(unittest.TestCase):
    def assertCell(self, resolver, cell, expected):
        result = resolver.cell(cell)
        self.assertTrue(result.available, (cell, result))
        self.assertEqual(result.value, expected, cell)

    def test_authority_old_vintage_december_cutoff_overlaps_prior_year(self):
        resolver, _ = evaluate([
            record(11, "2024-06-01", "Refund_A"),
            record(13, "2025-11-30T12:00:00", "refund_a"),
            record(17, "2025-12-01", "Refund_A"),
        ])
        # The November item appears in both columns; December belongs only
        # to prior year. 11 + 13 + 13 + 17 = 54, although source total is 41.
        self.assertCell(resolver, "KPI_2!C14", Decimal(24))
        self.assertCell(resolver, "KPI_2!D14", Decimal(30))
        self.assertCell(resolver, "KPI_2!B14", Decimal(54))
        self.assertCell(resolver, "KPI_1!B13", Decimal(41))

    def test_february_28_excludes_leap_day_and_late_february_28(self):
        resolver, _ = evaluate([
            record(2, "2024-02-01"),
            record(3, "2024-02-28"),
            record(5, "2024-02-28T12:00:00"),
            record(7, "2024-02-29"),
            record(11, "2024-03-01"),
        ], reporting_date="2024-02-29", stock_year=2024)
        self.assertCell(resolver, "KPI_1!D12", Decimal(5))
        self.assertCell(resolver, "KPI_1!D20", 2)
        # Rolling flow uses real February month-end, so it includes 2+3+5+7.
        self.assertCell(resolver, "KPI_2!C27", Decimal(17))
        self.assertCell(resolver, "KPI_2!C28", 4)
        # The stock calculation also includes March despite a February report.
        self.assertCell(resolver, "KPI_1!B12", Decimal(16))

    def test_last_day_timestamp_count_and_amount_windows_differ(self):
        resolver, _ = evaluate([
            record(7, "2025-12-31"),
            record(11, "2025-12-31T12:00:00"),
            record(13, "2026-01-01"),
        ], reporting_date="2026-01-31")
        self.assertCell(resolver, "KPI_1!B11", Decimal(7))
        self.assertCell(resolver, "KPI_1!B19", 1)
        self.assertCell(resolver, "KPI_2!D27", Decimal(7))
        self.assertCell(resolver, "KPI_2!D28", 2)
        # Both statuses are blank, but the subtraction excludes noon Dec 31
        # while its starting count includes it. Preserve the original result.
        self.assertCell(resolver, "KPI_2!D31", 1)

    def test_amount_bands_keep_the_negative_amount_sum_mismatch(self):
        resolver, _ = evaluate([record(amount, None) for amount in
                                (-4, 0, "0.5", 1, 2, 10, 100, 1000, 1001)])
        self.assertCell(resolver, "KPI_3!C6", 2)
        self.assertCell(resolver, "KPI_3!D6", Decimal("-2.5"))
        self.assertCell(resolver, "KPI_3!C7", 2)
        self.assertCell(resolver, "KPI_3!D7", Decimal(12))
        self.assertCell(resolver, "KPI_3!C8", 1)
        self.assertCell(resolver, "KPI_3!C9", 1)
        self.assertCell(resolver, "KPI_3!C10", 1)
        self.assertCell(resolver, "KPI_3!C11", 7)
        self.assertCell(resolver, "KPI_3!D11", Decimal("2110.5"))

    def test_kpi3_combines_blank_and_authority_statuses_in_every_amount_band(self):
        # Two independent populations deliberately exercise every threshold.
        # Authority refunds are case-insensitive, but spaces are significant.
        when = "2026-06-01"
        records = [record(value, when) for value in
                   (-4, 0, "0.5", 1, 2, 10, 11, 100, 101, 1000, 1001)]
        authority_amounts = (-6, 0, "0.25", 1, 3, 10, 12, 100, 102, 1000, 2000)
        for index, value in enumerate(authority_amounts):
            records.append(record(value, when, ("Refund_A", "refund_a", "ReFuNd_A")[index % 3]))
        # Each excluded category would visibly change a different band.
        records.extend([
            record(1, when, "Refund_C"), record(10, when, "No Refund"),
            record(100, when, "NoRefund"), record(1000, when, "Unknown"),
            record(2000, when, " Refund_A"), record(-100, when, "Refund_A "),
            record("0.5", when, " "),
        ])
        resolver, _ = evaluate(records, reporting_date="2026-06-30")
        # The <=1 amount sum includes -4 and -6; its count excludes both
        # negative records and both zero records, preserving the source rule.
        expected = {
            6: (4, Decimal("-7.25")), 7: (4, Decimal(25)),
            8: (4, Decimal(223)), 9: (4, Decimal(2203)),
            10: (2, Decimal(3001)), 11: (18, Decimal("5444.75")),
        }
        for row, (count, amount) in expected.items():
            with self.subTest(row=row):
                self.assertCell(resolver, f"KPI_3!C{row}", count)
                self.assertCell(resolver, f"KPI_3!D{row}", amount)

    def test_kpi3_authority_refunds_cover_every_fixed_vintage(self):
        records = []
        for number, year in enumerate(range(2017, 2027), 1):
            records.extend([
                record(number, f"{year}-01-01"),
                record(10 * number, f"{year}-12-31", "refund_a"),
            ])
            for excluded in ("Refund_C", "No Refund", "Pending", " Refund_A "):
                records.append(record(1000, f"{year}-06-01", excluded))
        records.extend([
            # A year-end timestamp after midnight is outside the <= boundary.
            record(500, "2018-12-31T12:00:00", "Refund_A"),
            # The fixed history finishes at 2026 even when later data exists.
            record(700, "2027-01-01", "Refund_A"),
        ])
        resolver, _ = evaluate(records, reporting_date="2026-06-30")
        expected_amounts = {
            13: 11, 14: 22, 15: 33, 16: 44, 17: 55,
            18: 66, 19: 77, 20: 88, 21: 99, 22: 110,
        }
        for row, amount in expected_amounts.items():
            with self.subTest(row=row):
                self.assertCell(resolver, f"KPI_3!C{row}", 2)
                self.assertCell(resolver, f"KPI_3!D{row}", Decimal(amount))
        self.assertCell(resolver, "KPI_3!C23", 20)
        self.assertCell(resolver, "KPI_3!D23", Decimal(605))
        # Amount bands have no date filter and therefore include 500 and 700.
        self.assertCell(resolver, "KPI_3!C11", 22)
        self.assertCell(resolver, "KPI_3!D11", Decimal(1805))

    def test_kpi3_mixed_statuses_keep_error_and_blank_dates_for_amount_bands(self):
        resolver, plan = evaluate([
            record("0.5", None, kind="error"),
            record(2, None, "Refund_A", kind="error"),
            record(3, None, "refund_a"), record(5, None),
            record(-7, None, "Refund_A", kind="error"),
            record(0, None, "Refund_A"),
            record(11, "2026-06-01"), record(13, "2026-06-02", "Refund_A"),
            record(17, None, "Refund_C", kind="error"),
            record(19, None, "No Refund"),
            record(23, "2026-06-03", "Unknown"),
            record(29, "2026-06-04", "Refund_A "),
        ], reporting_date="2026-06-30")
        self.assertCell(resolver, "KPI_3!C6", 1)
        self.assertCell(resolver, "KPI_3!D6", Decimal("-6.5"))
        self.assertCell(resolver, "KPI_3!C7", 3)
        self.assertCell(resolver, "KPI_3!D7", Decimal(10))
        self.assertCell(resolver, "KPI_3!C8", 2)
        self.assertCell(resolver, "KPI_3!D8", Decimal(24))
        self.assertCell(resolver, "KPI_3!C11", 6)
        self.assertCell(resolver, "KPI_3!D11", Decimal("27.5"))
        for row in (22, 23):
            self.assertCell(resolver, f"KPI_3!C{row}", 2)
            self.assertCell(resolver, f"KPI_3!D{row}", Decimal(24))
        self.assertCell(resolver, "KPI_1!B13", Decimal(76))
        self.assertCell(resolver, "KPI_1!B21", 4)
        self.assertEqual(plan.statistics["error_positive_dates"], 4)
        self.assertEqual(plan.statistics["blank_positive_dates"], 4)

    def test_authority_refunds_are_processed_in_kpi2_and_included_in_kpi3(self):
        resolver, _ = evaluate([
            record(17, "2026-06-01", "Refund_A"),
            record(0, "2026-06-01", "refund_a"),
            record(-3, "2026-06-01", "ReFuNd_A"),
            record(5, "2026-06-01"),
            record(11, "2026-06-01", "Refund_C"),
            record(13, "2026-06-01", "No Refund"),
            record(19, "2026-06-01", "Unknown"),
            record(23, "2026-06-01", " Refund_A"),
        ], reporting_date="2026-06-30")
        self.assertCell(resolver, "KPI_2!C27", Decimal(85))
        self.assertCell(resolver, "KPI_2!C28", 8)
        self.assertCell(resolver, "KPI_2!C31", 7)
        self.assertCell(resolver, "KPI_2!C34", Decimal(14))
        self.assertCell(resolver, "KPI_2!C30", Decimal(38))
        self.assertCell(resolver, "KPI_2!C38", Decimal(47))
        self.assertCell(resolver, "KPI_2!C39", 1)
        self.assertCell(resolver, "KPI_3!C11", 2)
        self.assertCell(resolver, "KPI_3!D11", Decimal(19))
        # Date-based counts include eligible zero/negative amounts, while the
        # amount-band counts require a strictly positive amount.
        self.assertCell(resolver, "KPI_3!C22", 4)
        self.assertCell(resolver, "KPI_3!D22", Decimal(19))
        self.assertCell(resolver, "KPI_3!C23", 4)
        self.assertCell(resolver, "KPI_3!D23", Decimal(19))

    def test_unknown_and_space_padded_statuses_count_as_processed_only(self):
        resolver, plan = evaluate([
            record(11, "2026-09-01", "Refund_C"),
            record(13, "2026-09-02", "Refund_A"),
            record(17, "2026-09-03", "No Refund"),
            record(19, "2026-09-04", "Pending"),
            record(23, "2026-09-05", " Refund_C "),
            record(29, "2026-09-06", ""),
        ])
        self.assertCell(resolver, "KPI_2!C27", Decimal(112))
        self.assertCell(resolver, "KPI_2!C28", 6)
        self.assertCell(resolver, "KPI_2!C31", 5)
        self.assertCell(resolver, "KPI_2!C30", Decimal(41))
        self.assertCell(resolver, "KPI_2!C38", Decimal(71))
        self.assertCell(resolver, "KPI_2!C39", 1)
        self.assertEqual(plan.statistics["unknown_status_records"], 2)

    def test_counts_are_records_not_unique_contracts(self):
        duplicate = record(10, "2026-09-01", "Refund_C", contract="duplicate")
        resolver, plan = evaluate([duplicate, duplicate])
        self.assertCell(resolver, "KPI_1!B21", 2)
        self.assertCell(resolver, "KPI_1!B13", Decimal(20))
        self.assertCell(resolver, "KPI_2!C31", 2)
        self.assertEqual(plan.statistics["records"], 2)

    def test_old_stock_floor_does_not_apply_to_processed_amounts(self):
        resolver, _ = evaluate([
            record(7, "1999-12-31", "Refund_C"),
            record(11, "2000-01-01", "Refund_C"),
            record(13, "2024-01-01", "Refund_C"),
        ])
        self.assertCell(resolver, "KPI_1!B10", Decimal(24))
        self.assertCell(resolver, "KPI_1!B18", 2)
        self.assertCell(resolver, "KPI_2!C13", Decimal(31))
        self.assertCell(resolver, "KPI_2!C17", Decimal(-7))
        self.assertGreater(resolver.cell("KPI_2!C16").value, 1)

    def test_empty_and_zero_amount_denominators_are_undefined_not_zero(self):
        empty, _ = evaluate()
        zero, _ = evaluate([record(0, "2026-09-01")])
        blank, _ = evaluate([record(None, "2026-09-01")])
        for resolver in (empty, zero, blank):
            self.assertCell(resolver, "KPI_2!C27", Decimal(0))
            ratio = resolver.cell("KPI_2!C36")
            self.assertIsNone(ratio.value)
            self.assertEqual(ratio.status, "undefined")
            self.assertEqual(ratio.reason, "division_by_zero")
        self.assertCell(empty, "KPI_2!C28", 0)
        self.assertCell(zero, "KPI_2!C28", 1)
        self.assertCell(blank, "KPI_2!C28", 1)
        self.assertCell(zero, "KPI_2!C37", Decimal(0))
        self.assertIsNone(empty.cell("KPI_2!C37").value)

    def test_unavailable_history_and_manual_refund_propagate(self):
        resolver, _ = evaluate([
            record(100, "2024-01-01"), record(200, "2025-01-01"),
            record(300, "2026-01-01"), record(10, "2026-05-01"),
            record(40, "2026-09-01"),
        ])
        for source, dependent in (("C20", "C21"), ("D20", "D21"), ("E20", "E21")):
            for address in (source, dependent):
                result = resolver.cell("KPI_2!" + address)
                self.assertEqual(result.status, "unavailable")
                self.assertIsNone(result.value)
                self.assertEqual(result.missing, ("KPI_2!" + source,))
        for address in ("G34", "B34", "G30", "B30", "G36", "G38", "B38", "G40", "B40"):
            result = resolver.cell("KPI_2!" + address)
            self.assertEqual(result.status, "unavailable", address)
            self.assertEqual(result.missing, ("KPI_2!G34",), address)
        # Missing one manual month does not block independent September facts.
        self.assertCell(resolver, "KPI_2!C30", Decimal(0))
        self.assertCell(resolver, "KPI_2!C38", Decimal(40))

    def test_explicit_manual_zero_is_valid_and_never_treated_as_missing(self):
        resolver, _ = evaluate([
            record(100, "2024-01-01"), record(200, "2025-01-01"),
            record(300, "2026-01-01"), record(10, "2026-05-01"),
            record(40, "2026-09-01"),
        ], manual={"KPI_2!C20": 0, "KPI_2!D20": "0,00", "KPI_2!E20": Decimal(0), "KPI_2!G34": 0})
        for address in ("C20", "D20", "E20", "G34"):
            result = resolver.cell("KPI_2!" + address)
            self.assertEqual(result.status, "manual_input")
            self.assertEqual(result.value, Decimal(0))
            self.assertEqual(result.missing, ())
        for address in ("C21", "D21", "E21"):
            self.assertCell(resolver, "KPI_2!" + address, Decimal(-1))
        self.assertCell(resolver, "KPI_2!G30", Decimal(0))
        self.assertCell(resolver, "KPI_2!G36", Decimal(0))

    def test_manual_value_is_not_silently_replaced_with_a_base_aggregate(self):
        resolver, _ = evaluate([record(10, "2026-05-01", "Refund_A")],
                               manual={"KPI_2!G34": 50})
        self.assertCell(resolver, "KPI_2!G34", Decimal(50))
        self.assertCell(resolver, "KPI_2!G30", Decimal(50))
        self.assertCell(resolver, "KPI_2!G36", Decimal(5))
        with self.assertRaisesRegex(ValueError, "Unknown manual input"):
            evaluate(manual={"KPI_2!C13": 0})

    def test_history_years_stay_fixed_when_reporting_in_2027(self):
        resolver, _ = evaluate([
            record(3, "2017-12-31"), record(5, "2018-01-01"),
            record(7, "2026-12-31"), record(11, "2027-01-01"),
        ], reporting_date="2027-09-30", stock_year=2027)
        self.assertCell(resolver, "KPI_3!B13", "< 2018")
        self.assertCell(resolver, "KPI_3!B14", 2018)
        self.assertCell(resolver, "KPI_3!B22", 2026)
        self.assertCell(resolver, "KPI_3!C23", 3)
        self.assertCell(resolver, "KPI_3!D23", Decimal(15))
        self.assertCell(resolver, "KPI_3!C11", 4)
        self.assertCell(resolver, "KPI_3!D11", Decimal(26))
        self.assertCell(resolver, "KPI_1!B12", Decimal(11))

    def test_midmonth_count_cutoff_differs_from_full_month_amount(self):
        resolver, _ = evaluate([
            record(2, "2026-09-01"), record(3, "2026-09-15T12:00:00"),
            record(5, "2026-09-16"), record(7, "2026-09-30"),
            record(11, "2026-09-30T12:00:00"), record(13, "2026-10-01"),
        ], reporting_date="2026-09-15")
        self.assertCell(resolver, "KPI_2!C28", 2)
        self.assertCell(resolver, "KPI_2!C27", Decimal(17))
        # 2 in count window minus 4 blank statuses in amount window = -2.
        self.assertCell(resolver, "KPI_2!C31", -2)
        self.assertCell(resolver, "KPI_2!C37", Decimal(-1))
        self.assertCell(resolver, "KPI_2!C39", 4)

    def test_error_and_blank_dates_still_participate_in_amount_only_bands(self):
        resolver, plan = evaluate([
            record("0.5", None, kind="error"), record(2, None),
            record(3, "2026-09-01"),
        ])
        self.assertCell(resolver, "KPI_1!B13", Decimal(3))
        self.assertCell(resolver, "KPI_1!B21", 1)
        self.assertCell(resolver, "KPI_3!C11", 3)
        self.assertCell(resolver, "KPI_3!D11", Decimal("5.5"))
        self.assertCell(resolver, "KPI_3!C23", 1)
        self.assertEqual(plan.statistics["error_positive_dates"], 1)
        self.assertEqual(plan.statistics["blank_positive_dates"], 1)


if __name__ == "__main__":
    unittest.main()
