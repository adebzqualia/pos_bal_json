"""Checks for information-loss risks in the structured report layout."""
from copy import deepcopy
from datetime import datetime
import json
from pathlib import Path
from types import SimpleNamespace
import unittest

from positive_balance_kpi.layout import make_sections
from positive_balance_kpi.engine import AggregationPlan, Resolver, serialize_cell


class LayoutTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.rules = json.loads((Path(__file__).parents[1] / "positive_balance_kpi/rules.json").read_text(encoding="utf-8"))

    def setUp(self):
        self.parameters = SimpleNamespace(reporting_date=datetime(2026, 9, 15), stock_year=2026,
                                          country="Belgium", currency="EUR", amount_unit="units")
        resolver = Resolver(self.rules, self.parameters)
        plan = AggregationPlan(resolver)
        plan.finish()
        resolver.plan = plan
        self.cells = {}
        for sheet, definition in self.rules["sheets"].items():
            self.cells[sheet] = {address: serialize_cell(f"{sheet}!{address}", item,
                                                        resolver.cell(f"{sheet}!{address}"), resolver)
                                 for address, item in definition["cells"].items()}
        self.helper = {"Date calculation": {"cells": self.cells["Date calculation"]}}

    def sections(self, sheet):
        return make_sections(sheet, self.cells[sheet], self.helper, self.parameters)

    def test_all_six_sections_and_row_labels_are_retained(self):
        sections = {sheet: self.sections(sheet) for sheet in ["KPI_1", "KPI_2", "KPI_3"]}
        self.assertEqual([len(v) for v in sections.values()], [2, 2, 2])
        self.assertEqual([len(s["rows"]) for s in sections["KPI_1"]], [4, 4])
        self.assertEqual([len(s["rows"]) for s in sections["KPI_2"]], [10, 13])
        self.assertEqual([len(s["rows"]) for s in sections["KPI_3"]], [6, 11])
        flow = sections["KPI_2"][1]
        self.assertEqual(flow["descriptions"][0]["text"], "Excluding current period")
        subheading = next(r for r in flow["rows"] if r["id"] == "row_32")
        self.assertEqual(subheading["label"], self.cells["KPI_2"]["A32"]["value"])
        self.assertEqual(subheading["kind"], "subheading")

    def test_merged_or_blank_slots_do_not_become_zero_or_totals(self):
        stock = self.sections("KPI_1")[0]
        for row_index in (0, 1, 3):
            for col in "CDEFGHIJKLMN":
                self.assertEqual(stock["rows"][row_index]["values"][col]["status"], "not_reported")
                self.assertIsNone(stock["rows"][row_index]["values"][col]["value"])
        vintage, flow = self.sections("KPI_2")
        for row in vintage["rows"]:
            if row["id"] in ("row_20", "row_21"):
                self.assertEqual(row["values"]["B"]["status"], "not_reported")
        for row in flow["rows"]:
            if row["id"] in ("row_31", "row_36", "row_37"):
                self.assertEqual(row["values"]["B"]["status"], "not_reported")
                self.assertEqual(row["values"]["B"]["source_address"], f"KPI_2!B{row['id'][4:]}")

    def test_missing_inputs_keep_their_status_and_dependency(self):
        vintage, flow = self.sections("KPI_2")
        history = next(r for r in vintage["rows"] if r["id"] == "row_20")
        manual = next(r for r in flow["rows"] if r["id"] == "row_34")
        self.assertEqual(history["values"]["C"]["status"], "unavailable")
        self.assertEqual(history["values"]["C"]["missing_inputs"], ["KPI_2!C20"])
        self.assertEqual(manual["values"]["G"]["status"], "unavailable")

    def test_midmonth_amount_and_count_periods_stay_different(self):
        current = self.sections("KPI_2")[1]["columns"][1]["period"]
        self.assertEqual(current["amount_date_bounds"]["end"], "2026-09-30T00:00:00")
        self.assertTrue(current["amount_date_bounds"]["end_inclusive"])
        self.assertEqual(current["flow_count_date_bounds"]["end"], "2026-09-16T00:00:00")
        self.assertFalse(current["flow_count_date_bounds"]["end_inclusive"])

    def test_static_history_is_not_moved_by_stock_year(self):
        self.parameters.stock_year = 2030
        section = self.sections("KPI_3")[1]
        self.assertEqual(section["fixed_history_years"], list(range(2018, 2027)))
        self.assertEqual(section["rows"][-2]["period"]["end"], "2026-12-31T00:00:00")

    def test_amount_first_band_preserves_count_sum_disagreement(self):
        band = self.sections("KPI_3")[0]["rows"][0]["amount_band"]
        self.assertEqual(band["count"]["lower"], 0)
        self.assertFalse(band["count"]["lower_inclusive"])
        self.assertIsNone(band["amount"]["lower"])

    def test_kpi3_declares_blank_or_authority_refund_for_both_breakdowns(self):
        amount, history = self.sections("KPI_3")
        self.assertEqual(amount["id"], "balances_by_amount")
        self.assertEqual(history["id"], "balances_by_positive_balance_date")
        for section in (amount, history):
            self.assertEqual(section["filter"]["operator"], "in")
            self.assertEqual(section["filter"]["logical_operator"], "or")
            self.assertEqual(section["filter"]["values"], ["", "Refund_A"])
            self.assertFalse(section["filter"]["case_sensitive"])
            self.assertFalse(section["filter"]["trim_whitespace"])
        for row in amount["rows"][:-1]:
            self.assertEqual(row["amount_band"]["decision_statuses"], ["", "Refund_A"])
        # Existing sheet text is preserved; only the semantic IDs/filter
        # metadata change, because KPI_3 no longer means just blank status.
        self.assertEqual(amount["title"], "By step of amount")
        self.assertEqual(history["title"], "By date of Positive balance (1)")

    def test_mismatched_detail_statuses_cannot_be_hidden_by_section_metadata(self):
        self.cells["KPI_3"]["D6"]["aggregations"] = self.cells["KPI_3"]["D6"]["aggregations"][:1]
        with self.assertRaisesRegex(ValueError, "inconsistent decision-status populations"):
            self.sections("KPI_3")

    def test_february_cutoff_does_not_expand_in_leap_year(self):
        self.parameters.stock_year = 2028
        february = self.sections("KPI_1")[0]["columns"][2]["period"]
        self.assertEqual(february["date_bounds"]["end"], "2028-02-28T00:00:00")

    def test_layout_does_not_mutate_evaluated_cells(self):
        before = deepcopy(self.cells)
        for sheet in ["KPI_1", "KPI_2", "KPI_3"]:
            self.sections(sheet)
        self.assertEqual(self.cells, before)


if __name__ == "__main__":
    unittest.main()
