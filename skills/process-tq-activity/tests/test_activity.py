"""End-to-end checks with synthetic exports only. No user data or Excel required."""
import json
import os
import subprocess
import sys
import tempfile
import unittest
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "process_activity.py"
CLOCK = datetime(2024, 1, 1, 23, 58)
GASES = ("NH3", "NO", "N2O", "NO2")


def make_batch(folder):
    """One sample crosses midnight. A second sample has zero inlet and outlet."""
    book = Workbook()
    sheet = book.active
    sheet.title = "Program"
    for i, (temp, hold, name) in enumerate([(100, 3, "A/Support"), (150, 3.5, "B")], 3):
        sheet[f"I{i}"], sheet[f"J{i}"], sheet[f"L{i}"] = 1, temp, hold
        sheet[f"N{i}"], sheet[f"O{i}"] = name, CLOCK.time()
    book.save(folder / "temperature-program.xlsx")
    for name in ("A", "B"):
        book = Workbook()
        sheet = book.active
        for j, gas in enumerate(GASES, 3):
            sheet.cell(6, j, gas + " area")
        for minute in range(-3, 10):
            row = minute + 11
            stamp = CLOCK + timedelta(minutes=minute)
            sheet.cell(row, 1, "Mon Jan 01 23:57:00 2024 bypass" if minute == -1 else stamp)
            if minute < 0:
                areas = (100, 80, 1, 2)
            elif minute < 4:
                areas = (50, 85, 3, 3)
            else:
                areas = (20, 50, 4, 1)
            for j, area in enumerate(areas, 3):
                sheet.cell(row, j, area if name == "A" else 0)
        book.save(folder / f"{name}.xlsx")
    calibration = folder / "local.json"
    calibration.write_text(json.dumps({
        "calibration_version": "synthetic-unit-test",
        "calibration": {g: [0, 1] for g in GASES},
    }), encoding="utf-8")
    return calibration


class ActivityTests(unittest.TestCase):
    def setUp(self):
        box = tempfile.TemporaryDirectory()
        self.addCleanup(box.cleanup)
        self.folder = Path(box.name)
        self.cal = make_batch(self.folder)

    def process(self, reaction, *extra, success=True):
        run = subprocess.run(
            [sys.executable, str(SCRIPT), str(self.folder), "--reaction", reaction,
             "--calibration", str(self.cal), *extra],
            cwd=self.folder, text=True, encoding="utf-8", capture_output=True,
            env={**os.environ, "PYTHONUTF8": "1"},
        )
        if not success:
            self.assertNotEqual(run.returncode, 0)
            self.assertNotIn("Traceback", run.stderr)
            self.assertFalse(list(self.folder.glob("处理结果*")))
            return run.stderr
        self.assertEqual(run.returncode, 0, run.stderr)
        raw, result = [Path(line) for line in run.stdout.splitlines()[-2:]]
        self.assertEqual(set(raw.parent.iterdir()), {raw, result})
        return raw, result

    def test_four_reactions_and_cached_values(self):
        expected = {
            "SSCR": [-6 / 82 * 100, (1 - 4 / 44) * 100, 2, 1],
            "FSCR": [-6 / 82 * 100, (1 - 4 / 44) * 100, 2, 1],
            "NH3氧化": [50, 80, 5, 2, 1],
            "NO氧化": [-5 / 80 * 100, 2, 1],
        }
        for reaction, values in expected.items():
            with self.subTest(reaction=reaction):
                raw, result = self.process(reaction)
                book = load_workbook(result, data_only=True)
                summary, trace = book["汇总"], book["取谱记录"]
                self.assertEqual([summary["B2"].value, summary["C2"].value], ["A/Support", "B"])
                self.assertEqual(trace["D1"].value, "synthetic-unit-test")
                self.assertEqual(trace["D5"].value, CLOCK + timedelta(minutes=8.5))
                for row, trio in enumerate([(8, 9, 10), (12, 13, 14), (16, 17, 18)], 3):
                    self.assertEqual(tuple(trace.cell(row, c).value for c in (5, 6, 7)), trio)
                    self.assertEqual(trace.cell(row, 8).value, CLOCK + timedelta(minutes=trio[0]-11))
                for i, value in enumerate(values):
                    self.assertAlmostEqual(summary.cell(3 + 5*i, 2).value, value)
                self.assertIsNone(summary["C3"].value)
                self.assertEqual(book["A"]["B9"].value, 50)
                book.close()
                if reaction == "NH3氧化":
                    formulas = load_workbook(result)
                    self.assertIn("'A'!V4", formulas["汇总"]["B8"].value)
                    self.assertIn("-'A'!M4", formulas["汇总"]["B13"].value)
                    self.assertEqual(formulas["A"]["B9"].value, "=AVERAGE(B6:B8)")
                    formulas.close()
                    points = load_workbook(raw, data_only=True)
                    self.assertEqual(points["A"]["H12"].value, 50)
                    points.close()
        self.assertEqual(len(list(self.folder.glob("处理结果*"))), 4)

    def test_missing_calibration(self):
        self.cal = ROOT / "assets" / "calibration.example.json"
        self.assertIn("calibration_version", self.process("SSCR", success=False))

    def test_partial_area_row(self):
        book = load_workbook(self.folder / "A.xlsx")
        book.active["E12"] = None
        book.save(self.folder / "A.xlsx")
        book.close()
        self.assertIn("E12", self.process("SSCR", success=False))

    def test_no_cross_stage_substitution(self):
        path = self.folder / "temperature-program.xlsx"
        book = load_workbook(path)
        book.active["L4"] = 1
        book.save(path)
        book.close()
        self.assertIn("150", self.process("NO-oxidation", success=False))


if __name__ == "__main__":
    unittest.main()
