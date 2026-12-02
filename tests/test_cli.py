"""CLI behavior tests: explicit metadata, safe writes and isolated batches."""

from contextlib import redirect_stderr, redirect_stdout
import io
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from positive_balance_kpi.cli import main


PARAMETERS_WITHOUT_COUNTRY = ["--reporting-date", "2026-09-30", "--currency", "EUR", "--stock-year", "2026", "--amount-unit", "units"]
PARAMETERS = [*PARAMETERS_WITHOUT_COUNTRY, "--country", "Belgium"]


def fake_report(partial=False):
    return {
        "completeness": {"status": "partial" if partial else "complete", "unavailable_cells": ["KPI_2!C20"] if partial else [], "missing_manual_inputs": ["KPI_2!C20"] if partial else []},
        "source": {"statistics": {"records": 3}},
    }


class CliTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.input = self.root / "source.xlsx"
        self.input.write_bytes(b"input is mocked by calculation tests")
        self.output = self.root / "result.json"

    def tearDown(self):
        self.tmp.cleanup()

    def call(self, argv):
        with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
            return main([str(x) for x in argv])

    @patch("positive_balance_kpi.cli.calculate", return_value=fake_report())
    def test_single_report_and_explicit_overwrite(self, calculate):
        argv = [self.input, "--output", self.output, *PARAMETERS]
        self.assertEqual(self.call(argv), 0)
        expected = {**fake_report(), "parameter_sources": {"country": "command_line"}}
        self.assertEqual(json.loads(self.output.read_text()), expected)
        self.assertEqual(self.call(argv), 2)
        self.assertEqual(calculate.call_count, 1)
        self.assertEqual(self.call([*argv, "--overwrite"]), 0)
        self.assertEqual(calculate.call_count, 2)

    @patch("positive_balance_kpi.cli.calculate", return_value=fake_report(True))
    def test_require_complete_saves_partial_before_exit_three(self, calculate):
        self.assertEqual(self.call([self.input, "--output", self.output, *PARAMETERS, "--require-complete"]), 3)
        self.assertTrue(self.output.exists())
        self.assertEqual(json.loads(self.output.read_text())["completeness"]["status"], "partial")

    @patch("positive_balance_kpi.cli.calculate")
    def test_missing_metadata_and_input_overwrite_fail(self, calculate):
        self.assertEqual(self.call([self.input, "--output", self.output]), 2)
        self.assertEqual(self.call([self.input, "--output", self.input, *PARAMETERS, "--overwrite"]), 2)
        self.assertFalse(calculate.called)
        self.assertEqual(self.input.read_bytes(), b"input is mocked by calculation tests")

    def test_batch_isolated_errors_and_relative_paths(self):
        folder = self.root / "batch"
        (folder / "sub").mkdir(parents=True)
        (folder / "good.xlsx").write_bytes(b"good")
        (folder / "sub" / "good.xlsx").write_bytes(b"good nested")
        (folder / "broken.xlsx").write_bytes(b"bad")
        out = self.root / "out"

        def calculate(path, *args, **kwargs):
            if Path(path).name == "broken.xlsx":
                raise ValueError("test broken input")
            return fake_report()

        with patch("positive_balance_kpi.cli.calculate", side_effect=calculate):
            code = self.call([folder, "--output-dir", out, "--recursive", *PARAMETERS])
        self.assertEqual(code, 2)
        manifest = json.loads((out / "batch_manifest.json").read_text())
        self.assertEqual(manifest["summary"], {"total": 3, "ok": 2, "partial": 0, "errors": 1})
        self.assertTrue((out / "good.json").exists())
        self.assertTrue((out / "sub" / "good.json").exists())

    @patch("positive_balance_kpi.cli.calculate", return_value=fake_report())
    def test_per_file_config_supplies_metadata_and_overrides_cli(self, calculate):
        config = self.root / "config.json"
        config.write_text(json.dumps({"defaults": {"reporting_date": "2026-09-30", "currency": "EUR", "stock_year": 2026, "amount_unit": "units", "country": "Default"}, "files": {"source.xlsx": {"country": "Belgium"}}}))
        self.assertEqual(self.call([self.input, "--output", self.output, "--batch-config", config, "--country", "CLI default"]), 0)
        self.assertEqual(calculate.call_args.args[1].country, "Belgium")
        self.assertEqual(calculate.call_args.args[1].stock_year, 2026)
        self.assertEqual(json.loads(self.output.read_text())["parameter_sources"]["country"], "per_file_config")

    @patch("positive_balance_kpi.cli.calculate", return_value=fake_report())
    def test_country_from_filename_single_preserves_exact_stem(self, calculate):
        for index, name in enumerate(("BELGIUM.xlsx", "  CoUnTrY (1)  .xlsx")):
            with self.subTest(name=name):
                source = self.root / name
                source.write_bytes(b"mock input")
                output = self.root / f"country_{index}.json"
                self.assertEqual(self.call([source, "--output", output, *PARAMETERS_WITHOUT_COUNTRY, "--country-from-filename"]), 0)
                self.assertEqual(calculate.call_args.args[1].country, source.stem)
                self.assertEqual(json.loads(output.read_text())["parameter_sources"]["country"], "filename")

    @patch("positive_balance_kpi.cli.calculate", return_value=fake_report())
    def test_country_from_filename_assigns_distinct_batch_labels(self, calculate):
        folder = self.root / "countries"
        folder.mkdir()
        for name in ("FRANCE.xlsx", "GERMANY.xlsx"):
            (folder / name).write_bytes(b"mock input")
        out = self.root / "country_reports"
        self.assertEqual(self.call([folder, "--output-dir", out, *PARAMETERS_WITHOUT_COUNTRY, "--country-from-filename"]), 0)
        countries = {Path(call.args[0]).name: call.args[1].country for call in calculate.call_args_list}
        self.assertEqual(countries, {"FRANCE.xlsx": "FRANCE", "GERMANY.xlsx": "GERMANY"})
        manifest = json.loads((out / "batch_manifest.json").read_text())
        self.assertTrue(manifest["country_from_filename"])
        self.assertEqual({item["parameters"]["country"] for item in manifest["files"]}, {"FRANCE", "GERMANY"})
        self.assertTrue(all(item["country_source"] == "filename" for item in manifest["files"]))

    @patch("positive_balance_kpi.cli.calculate", return_value=fake_report())
    def test_country_filename_default_and_per_file_precedence(self, calculate):
        config = self.root / "country_config.json"
        source = self.root / "BELGIUM.xlsx"
        source.write_bytes(b"mock input")
        defaults = {"reporting_date": "2026-09-30", "currency": "EUR", "stock_year": 2026, "amount_unit": "units", "country": "Configured default"}
        cases = (
            (False, {}, "Configured default", "defaults"),
            (True, {}, "BELGIUM", "filename"),
            (True, {"BELGIUM.xlsx": {"country": "Belgium official"}}, "Belgium official", "per_file_config"),
        )
        for index, (from_filename, overrides, expected, provenance) in enumerate(cases):
            with self.subTest(provenance=provenance):
                config.write_text(json.dumps({"defaults": defaults, "files": overrides}))
                output = self.root / f"precedence_{index}.json"
                flags = ["--country-from-filename"] if from_filename else []
                self.assertEqual(self.call([source, "--output", output, "--batch-config", config, *flags]), 0)
                self.assertEqual(calculate.call_args.args[1].country, expected)
                self.assertEqual(json.loads(output.read_text())["parameter_sources"]["country"], provenance)

    @patch("positive_balance_kpi.cli.calculate")
    def test_country_filename_opt_in_and_other_parameters_still_required(self, calculate):
        # A filename does not supply country without the flag.
        self.assertEqual(self.call([self.input, "--output", self.output, *PARAMETERS_WITHOUT_COUNTRY]), 2)
        # The flag never supplies dates, currency, stock year, or amount units.
        self.assertEqual(self.call([self.input, "--output", self.output, "--country-from-filename"]), 2)
        self.assertFalse(calculate.called)
        self.assertFalse(self.output.exists())

    @patch("positive_balance_kpi.cli.calculate")
    def test_country_options_are_mutually_exclusive(self, calculate):
        with self.assertRaises(SystemExit) as raised:
            self.call([self.input, "--output", self.output, *PARAMETERS, "--country-from-filename"])
        self.assertEqual(raised.exception.code, 2)
        self.assertFalse(calculate.called)
        self.assertFalse(self.output.exists())

    @patch("positive_balance_kpi.cli.calculate")
    def test_batch_name_collision_is_reported_not_overwritten(self, calculate):
        folder = self.root / "batch"
        folder.mkdir()
        (folder / "same.xlsx").write_bytes(b"one")
        (folder / "same.xlsm").write_bytes(b"two")
        out = self.root / "out"
        self.assertEqual(self.call([folder, "--output-dir", out, *PARAMETERS]), 2)
        manifest = json.loads((out / "batch_manifest.json").read_text())
        self.assertEqual(manifest["summary"]["errors"], 2)
        self.assertFalse(calculate.called)
        self.assertFalse((out / "same.json").exists())

    @patch("positive_balance_kpi.cli.calculate")
    def test_parameter_file_cannot_be_output(self, calculate):
        manual = self.root / "manual.json"
        manual.write_text('{"KPI_2!G34": 0}')
        self.assertEqual(self.call([self.input, "--output", manual, "--manual-inputs", manual, "--overwrite", *PARAMETERS]), 2)
        self.assertEqual(manual.read_text(), '{"KPI_2!G34": 0}')
        self.assertFalse(calculate.called)

    @patch("positive_balance_kpi.cli.calculate")
    def test_duplicate_json_keys_are_rejected(self, calculate):
        config = self.root / "config.json"
        config.write_text('{"defaults": {}, "defaults": {}}')
        self.assertEqual(self.call([self.input, "--output", self.output, "--batch-config", config, *PARAMETERS]), 2)
        self.assertFalse(calculate.called)


if __name__ == "__main__":
    unittest.main()
