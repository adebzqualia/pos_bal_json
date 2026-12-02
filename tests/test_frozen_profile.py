"""A formula profile remains usable when the reporting sheets are removed."""
from contextlib import redirect_stdout, redirect_stderr
import io
import json
from pathlib import Path
import tempfile
import unittest

from freeze_profile import main as freeze_main
from positive_balance_kpi.mixed import process_file, run_folder
from test_mixed import PARAMETERS, RECORDS, MANUAL
from test_profiles import full_fixture, base_fixture


class FrozenProfileTests(unittest.TestCase):
    def test_freeze_and_relative_config_path_run_from_base_only(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            full = root/'full.xlsx'
            full_fixture(full, RECORDS, profile='france')
            profile = root/'profiles'/'custom.json'
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                self.assertEqual(freeze_main([str(full),'--output',str(profile)]),0)
            spec = json.loads(profile.read_text())
            self.assertEqual(spec['validation_status'],'not_independently_validated')
            self.assertNotIn('cached_value',json.dumps(spec))
            quarter = root/'Q2_2026'
            (quarter/'base').mkdir(parents=True)
            (quarter/'non_base').mkdir()
            base_fixture(quarter/'base'/'Example.xlsx', RECORDS)
            (quarter/'config.json').write_text(json.dumps({'defaults':PARAMETERS,'files':{
                'base/Example.xlsx':{'profile':'../profiles/custom.json','manual_inputs':MANUAL}}}))
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                result = run_folder(quarter,output_directory=root/'output')
            self.assertEqual(result['summary']['errors'],0)
            report = json.loads(Path(result['output']).read_text())['reports'][0]
            self.assertEqual(report['source']['mode'],'base_only')
            self.assertEqual(report['source_sheets']['KPI_1']['cells']['B13']['value'],550)
            self.assertEqual(report['source_sheets']['KPI_3']['cells']['D11']['value'],320)
            self.assertEqual(report['source']['data_sheets_read'],['Base'])

    def test_freeze_cannot_overwrite_input_or_existing_profile(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/'full.xlsx'
            full_fixture(path, RECORDS, profile='france')
            original=path.read_bytes()
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                self.assertEqual(freeze_main([str(path),'--output',str(path),'--overwrite']),2)
                output=Path(tmp)/'rules.json'
                self.assertEqual(freeze_main([str(path),'--output',str(output)]),0)
                saved=output.read_bytes()
                self.assertEqual(freeze_main([str(path),'--output',str(output)]),2)
            self.assertEqual(path.read_bytes(),original)
            self.assertEqual(output.read_bytes(),saved)


if __name__=='__main__':
    unittest.main()
