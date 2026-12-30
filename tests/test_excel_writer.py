"""Unit tests for Module 2b (`auto_report.excel_writer`) verifying pure numeric cell output."""
from __future__ import annotations

import tempfile
import unittest
from datetime import datetime
from pathlib import Path

import openpyxl

from auto_report.excel_writer import (
    write_nanhua_event_xlsx,
    write_rainfall_comparison_xlsx,
)


class TestExcelWriter(unittest.TestCase):
    def test_write_nanhua_event_cells_are_numeric(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "NanhuaEvent_test.xlsx"
            res = write_nanhua_event_xlsx(
                start_date="2026-08-21",
                end_date="2026-08-21",
                event_sheet_name="TEST_EVENT",
                dst_xlsx=out_path,
            )
            self.assertTrue(res.exists())
            wb = openpyxl.load_workbook(res, data_only=False)
            ws = wb["TEST_EVENT"]
            # Check row 7 (2026-08-21 hour 1): water level, inflow, silt-flushing, Guanshan level
            self.assertIsInstance(ws.cell(7, 2).value, int)
            for col in (3, 4, 7, 13, 14, 15, 24, 30):
                val = ws.cell(7, col).value
                self.assertIsNotNone(val, f"Col {col} should not be None")
                self.assertIsInstance(val, (int, float), f"Col {col} must be numeric, got {type(val)}")

    def test_write_rainfall_comparison_cells_are_numeric(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            wrasb_csv = Path(tmp) / "wrasb.csv"
            lines = ["南化水庫"]
            for h in range(1, 7):
                lines.append(f"2026/09/01 {h:02d}:00,{h * 1.5:.1f}")
            wrasb_csv.write_text("\n".join(lines), encoding="utf-8-sig")

            out_path = Path(tmp) / "cmp_test.xlsx"
            res = write_rainfall_comparison_xlsx(wrasb_csv, dst_xlsx=out_path)
            self.assertTrue(res.exists())

            wb = openpyxl.load_workbook(res, data_only=False)
            ws = wb["南化水庫預報雨量"]
            last_r = ws.max_row
            self.assertEqual(ws.cell(last_r, 1).value, datetime(2026, 9, 1, 1, 0))
            self.assertIsInstance(ws.cell(last_r, 2).value, float)
            self.assertIsInstance(ws.cell(last_r, 3).value, float)
            self.assertAlmostEqual(ws.cell(last_r, 4).value, 1.5)
            self.assertAlmostEqual(ws.cell(last_r, 9).value, 9.0)


if __name__ == "__main__":
    unittest.main()
