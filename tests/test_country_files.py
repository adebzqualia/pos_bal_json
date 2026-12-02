"""Real Base-only country-file regressions, without mocking calculations.

Country names label the report; they must never select or filter Base records.
The original template's manual exceptions remain explicit for every country.
"""

from contextlib import redirect_stderr, redirect_stdout
from datetime import datetime
import io
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

from positive_balance_kpi.cli import main
from positive_balance_kpi.engine import Parameters, calculate
from test_reader import write_fixture


PACKAGE_ROOT = Path(__file__).resolve().parents[1]
COMMON_ARGUMENTS = ["--reporting-date", "2026-09-30", "--stock-year", "2026",
                    "--currency", "EUR", "--amount-unit", "units"]
MANUAL_INPUTS = {"KPI_2!C20": 0, "KPI_2!D20": 200,
                 "KPI_2!E20": 40, "KPI_2!G34": 20}
EXPECTED_MISSING_OUTPUTS = {
    "KPI_2!C20", "KPI_2!D20", "KPI_2!E20",
    "KPI_2!C21", "KPI_2!D21", "KPI_2!E21",
    "KPI_2!G34", "KPI_2!B34", "KPI_2!G30", "KPI_2!B30",
    "KPI_2!G36", "KPI_2!G38", "KPI_2!B38", "KPI_2!G40", "KPI_2!B40",
}


def metric_values(report):
    """Exclude presentation metadata while comparing every computed metric."""
    return {(sheet, address): (cell["value"], cell["status"], cell.get("missing_inputs", []))
            for sheet, data in report["kpis"].items()
            for address, cell in data["cells"].items()
            if cell["unit"]["kind"] in {"amount", "count", "percentage"}}


class CountryFileTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name)
        # Every denominator in the reference is nonzero, so missing manual
        # values are the sole reason for the expected 15 unavailable cells.
        records = [
            (100, "2024-06-01", "Refund_C"),
            (200, "2025-06-01", ""),
            (50, "2026-01-01", "Refund_C"),
            (10, "2026-04-01", "Refund_C"),
            (20, "2026-05-01", "Refund_A"),
            (30, "2026-06-01", "No Refund"),
            (40, "2026-07-01", ""),
            (50, "2026-08-01", "Refund_C"),
            (60, "2026-09-01", ""),
        ]
        self.fixture_rows = [
            (3, {"A3": "Contract number", "B3": "Amount", "C3": "Date of positive balance",
                 "D3": "Decision Status", "E3": "Country"})
        ]
        for row, (amount, when, status) in enumerate(records, 7):
            self.fixture_rows.append((row, {f"A{row}": f"contract-{row}", f"B{row}": ("n", amount),
                                           f"C{row}": when, f"D{row}": status,
                                           f"E{row}": "An unrelated optional country value"}))

    def tearDown(self):
        self.temporary.cleanup()

    def workbook(self, name):
        path = self.root / name
        path.parent.mkdir(parents=True, exist_ok=True)
        write_fixture(path, self.fixture_rows)
        return path

    def parameters(self, country, currency="EUR", amount_unit="units"):
        return Parameters(datetime(2026, 9, 30), currency, country, 2026, amount_unit)

    def run_cli(self, arguments):
        stdout, stderr = io.StringIO(), io.StringIO()
        with redirect_stdout(stdout), redirect_stderr(stderr):
            code = main([str(value) for value in arguments])
        return code, stdout.getvalue(), stderr.getvalue()

    def test_arbitrary_country_names_do_not_change_any_metric(self):
        reports = []
        for filename, country in (("FRANCE.xlsx", "France"), ("GERMANY.xlsx", "Germany"),
                                  ("report for United Kingdom.xlsx", "United Kingdom")):
            source = self.workbook(filename)
            with ZipFile(source) as archive:
                self.assertEqual([name for name in archive.namelist() if name.startswith("xl/worksheets/")],
                                 ["xl/worksheets/sheet1.xml"])
            report = calculate(source, self.parameters(country), manual_inputs=MANUAL_INPUTS)
            self.assertEqual(report["source"]["reader"]["sheets_read"], ["Base"])
            self.assertFalse(report["source"]["other_sheets_read"])
            self.assertEqual(report["source"]["statistics"]["records"], 9)
            self.assertEqual(report["kpis"]["KPI_1"]["cells"]["B13"]["value"], 560)
            self.assertEqual(report["parameters"]["country"], country)
            for sheet, address in (("KPI_1", "B4"), ("KPI_2", "B4"), ("KPI_3", "A1")):
                self.assertEqual(report["kpis"][sheet]["cells"][address]["value"], country)
            reports.append(report)
        self.assertEqual(metric_values(reports[0]), metric_values(reports[1]))
        self.assertEqual(metric_values(reports[0]), metric_values(reports[2]))

    def test_filename_country_is_not_inferred_without_opt_in(self):
        source = self.workbook("FRANCE.xlsx")
        output = self.root / "France.json"
        code, _, error = self.run_cli([source, "--output", output, *COMMON_ARGUMENTS])
        self.assertEqual(code, 2)
        self.assertIn("country", error)
        self.assertFalse(output.exists())

    def test_batch_filename_opt_in_labels_each_report_without_filtering(self):
        self.workbook("country_inputs/FRANCE.xlsx")
        self.workbook("country_inputs/GERMANY.xlsx")
        output = self.root / "country_reports"
        code, _, errors = self.run_cli([self.root / "country_inputs", "--output-dir", output,
                                       "--country-from-filename", *COMMON_ARGUMENTS])
        self.assertEqual(code, 0, errors)
        reports = [json.loads((output / f"{name}.json").read_text(encoding="utf-8"))
                   for name in ("FRANCE", "GERMANY")]
        self.assertEqual([r["parameters"]["country"] for r in reports], ["FRANCE", "GERMANY"])
        self.assertEqual(metric_values(reports[0]), metric_values(reports[1]))
        manifest = json.loads((output / "batch_manifest.json").read_text(encoding="utf-8"))
        self.assertEqual(manifest["summary"], {"total": 2, "ok": 0, "partial": 2, "errors": 0})

    def test_non_eur_currency_and_scale_are_metadata_not_hidden_conversion(self):
        source = self.workbook("UNITED_KINGDOM.xlsx")
        euros = calculate(source, self.parameters("United Kingdom"), manual_inputs=MANUAL_INPUTS)
        sterling = calculate(source, self.parameters("United Kingdom", "GBP", "thousands"),
                             manual_inputs=MANUAL_INPUTS)
        self.assertEqual(metric_values(euros), metric_values(sterling))
        amount = sterling["kpis"]["KPI_1"]["cells"]["B13"]
        self.assertEqual(amount["value"], 560)
        self.assertEqual(amount["unit"], {"kind": "amount", "currency": "GBP", "scale": 1000})
        # Blank-status 40 and 60, plus the authority refund of 20.
        self.assertEqual(sterling["kpis"]["KPI_3"]["cells"]["C8"]["value"], 3)
        self.assertEqual(sterling["kpis"]["KPI_3"]["cells"]["D8"]["value"], 120)
        self.assertIn("SOURCE_CURRENCY_LABELS_DIFFER", {issue["code"] for issue in sterling["issues"]})

    def test_partial_fifteen_is_missing_inputs_not_a_country_failure(self):
        source, output = self.workbook("GERMANY.xlsx"), self.root / "Germany.json"
        code, _, messages = self.run_cli([source, "--output", output, "--country", "Germany", *COMMON_ARGUMENTS])
        self.assertEqual(code, 0, messages)
        report = json.loads(output.read_text(encoding="utf-8"))
        self.assertEqual(report["completeness"]["status"], "partial")
        self.assertEqual(set(report["completeness"]["missing_manual_inputs"]), set(MANUAL_INPUTS))
        self.assertEqual(set(report["completeness"]["unavailable_cells"]), EXPECTED_MISSING_OUTPUTS)
        self.assertNotIn("ZERO_DENOMINATORS", {issue["code"] for issue in report["issues"]})
        self.assertIn("15 unavailable cells", messages)

    def test_confirmed_manual_values_resolve_exactly_the_expected_dependencies(self):
        source = self.workbook("FRANCE.xlsx")
        manual_only = calculate(source, self.parameters("France"), manual_inputs={"KPI_2!G34": 20})
        self.assertEqual(set(manual_only["completeness"]["unavailable_cells"]),
                         {f"KPI_2!{col}{row}" for col in "CDE" for row in (20, 21)})
        complete = calculate(source, self.parameters("France"), manual_inputs=MANUAL_INPUTS)
        self.assertEqual(complete["completeness"]["status"], "complete")
        self.assertEqual(complete["completeness"]["missing_manual_inputs"], [])
        self.assertEqual(complete["completeness"]["unavailable_cells"], [])
        self.assertEqual(complete["kpis"]["KPI_2"]["cells"]["G34"]["value"], 20)
        self.assertEqual(complete["kpis"]["KPI_2"]["cells"]["G34"]["status"], "manual_input")

    def test_generic_module_command_exports_the_authoritative_kpi_rules(self):
        source = self.workbook("FRANCE.xlsx")
        output = self.root / "positive_balance_kpi.json"
        process = subprocess.run([sys.executable, "-m", "positive_balance_kpi", str(source),
                                  "--output", str(output), "--country-from-filename", *COMMON_ARGUMENTS],
                                 cwd=PACKAGE_ROOT, capture_output=True, text=True, timeout=30)
        self.assertEqual(process.returncode, 0, process.stderr)
        report = json.loads(output.read_text(encoding="utf-8"))
        self.assertEqual(report["parameters"]["country"], "FRANCE")
        self.assertEqual(report["parameter_sources"]["country"], "filename")
        self.assertEqual(report["kpis"]["KPI_1"]["cells"]["B13"]["value"], 560)
        self.assertEqual(report["kpis"]["KPI_3"]["cells"]["C8"]["value"], 3)
        self.assertEqual(report["kpis"]["KPI_3"]["cells"]["D8"]["value"], 120)

    def test_generic_public_python_api_exports_the_authoritative_kpi_rules(self):
        from positive_balance_kpi import Parameters as PublicParameters
        from positive_balance_kpi import calculate as public_calculate

        self.assertIs(PublicParameters, Parameters)
        self.assertIs(public_calculate, calculate)
        source = self.workbook("FRANCE.xlsx")
        report = public_calculate(source, PublicParameters(datetime(2026, 9, 30), "EUR", "France", 2026, "units"),
                                  manual_inputs=MANUAL_INPUTS)
        self.assertEqual(report["parameters"]["country"], "France")
        self.assertEqual(report["kpis"]["KPI_1"]["cells"]["B13"]["value"], 560)
        self.assertEqual(report["kpis"]["KPI_3"]["cells"]["C11"]["value"], 4)
        self.assertEqual(report["kpis"]["KPI_3"]["cells"]["D11"]["value"], 320)
        self.assertEqual(report["completeness"]["status"], "complete")


if __name__ == "__main__":
    unittest.main()
