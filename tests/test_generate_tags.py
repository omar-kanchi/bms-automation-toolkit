import csv
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from openpyxl import Workbook
from generate_tags import COLUMNS, ValidationError, build_tags, load_points, main, parse_value, write_outputs

ROOT = Path(__file__).resolve().parents[1]

class ToolkitTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.path = Path(self.tmp.name)

    def workbook(self, rows, name="Points", header=COLUMNS):
        wb = Workbook()
        ws = wb.active
        ws.title = name
        ws.append(list(header))
        for row in rows:
            ws.append(row)
        file = self.path / "points.xlsx"
        wb.save(file)
        return file

    def test_sample_cli(self):
        result = subprocess.run([sys.executable, str(ROOT / "generate_tags.py"), str(ROOT / "examples" / "point_schedule.xlsx"), "--out", str(self.path / "out")], capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("9 memory tags across 3", result.stdout)
        output = json.loads((self.path / "out" / "ignition_tags.json").read_text())
        folders = output["tags"][0]["tags"]
        self.assertEqual([f["name"] for f in folders], ["CRAC_01", "PDU_01", "UPS_01"])
        tags = [t for f in folders for t in f["tags"]]
        self.assertEqual(len(tags), 9)
        self.assertTrue(all(t["valueSource"] == "memory" for t in tags))
        with (self.path / "out" / "point_inventory.csv").open() as f:
            self.assertEqual(len(list(csv.DictReader(f))), 9)

    def test_duplicate_case_insensitive(self):
        path = self.workbook([("UPS_01", "Voltage", "float", 1, "V", ""), ("UPS_01", "voltage", "float", 2, "V", "")])
        with self.assertRaisesRegex(ValidationError, "Row 3: duplicate point"):
            load_points(path)

    def test_bad_equipment_name(self):
        with self.assertRaisesRegex(ValidationError, "Row 2: equipment"):
            load_points(self.workbook([("UPS/01", "Voltage", "float", 1, "V", "")]))

    def test_formula_rejected(self):
        with self.assertRaisesRegex(ValidationError, "formulas"):
            load_points(self.workbook([("UPS_01", "Voltage", "float", "=2+2", "V", "")]))

    def test_bad_type(self):
        with self.assertRaisesRegex(ValidationError, "data_type"):
            load_points(self.workbook([("UPS_01", "Voltage", "decimal", 1, "V", "")]))

    def test_invalid_initial_values(self):
        for kind, value in [("bool", "yes"), ("int", 1.5), ("int", 2**31), ("float", "NaN"), ("float", float("inf")), ("float", True), ("int", True), ("str", None)]:
            with self.subTest(kind=kind, value=value):
                with self.assertRaises(ValidationError):
                    parse_value(value, kind)

    def test_empty_or_wrong_sheet(self):
        with self.assertRaisesRegex(ValidationError, "no points"):
            load_points(self.workbook([]))
        with self.assertRaisesRegex(ValidationError, "missing worksheet"):
            load_points(self.workbook([], name="Sheet1"))

    def test_wrong_header(self):
        with self.assertRaisesRegex(ValidationError, "expected columns"):
            load_points(self.workbook([], header=("equipment", "point")))

    def test_no_outputs_on_validation_error(self):
        args = [str(self.workbook([("UPS_01", "State", "bool", "invalid", "", "")])), "--out", str(self.path / "out")]
        self.assertEqual(main(args), 1)
        self.assertFalse((self.path / "out").exists())

    def test_overwrite_opt_in(self):
        points = load_points(ROOT / "examples" / "point_schedule.xlsx")
        out = self.path / "out"
        write_outputs(points, out)
        with self.assertRaisesRegex(ValidationError, "output exists"):
            write_outputs(points, out)
        write_outputs(points, out, force=True)
        self.assertEqual(json.loads((out / "ignition_tags.json").read_text()), build_tags(points))

if __name__ == "__main__":
    unittest.main()
