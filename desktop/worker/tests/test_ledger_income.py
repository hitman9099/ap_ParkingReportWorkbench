"""Offline regression checks for the exported monthly income columns."""

from datetime import date
from decimal import Decimal
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
from unittest import TestCase

from openpyxl import Workbook, load_workbook

WORKER = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(WORKER), str(WORKER.parents[1])]

from ledger import write_ledger
from parking_batch import save_manifest
from parking_channel_report import build_report


class TestLedgerIncome(TestCase):
    def export_copy(self, folder, amounts, *, has_completion=True):
        source, output = folder / "台账.xlsx", folder / "台账副本.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        headers = ["地块名称", "月总停车时长（小时）", "规划车位数", "平均每日停车量（辆）",
                   "月租车辆数（辆，参考）", "泊位利用率", "是否出现过饱和情况",
                   "实际月收入（元）", "预算月收入（元）"]
        sheet.append(headers + (["月收入完成率"] if has_completion else []))
        manifest, rents, bills = [], {}, {}
        for row, amount in enumerate(amounts, 2):
            name = f"合成车场{row}"
            sheet.append([name, None, 1, None, None, f'=IFERROR(B{row}/(C{row}*24),"")',
                          None, None, None, *([0.5] if has_completion else [])])
            manifest.append({"source_name": name, "matched_name": name, "project_code": str(row),
                             "state": "empty", "channels": [{"channel": "入口", "channel_id": "1",
                                                             "state": "empty", "expected_rows": 0}]})
            rents[name] = (0, Decimal(0), "")
            bills[name] = {"state": "verified", "amount": amount}
        last = len(amounts) + 1
        sheet.append(["合计", None, None, None, None, None, None,
                      f"=SUM(H2:H{last})", f"=SUM(I2:I{last})",
                      *([f'=IFERROR(H{last + 1}/I{last + 1},"")'] if has_completion else [])])
        workbook.save(source)
        workbook.close()
        manifest_path, report = folder / "进度.json", folder / "汇总.xlsx"
        day = date(2026, 11, 20)
        save_manifest(manifest_path, manifest, {})
        build_report(manifest_path, report, day, day)
        write_ledger(source, report, output, day, day, rents=rents, bills=bills)
        return output

    def test_budget_drops_digits_by_magnitude_in_saved_copy(self):
        with TemporaryDirectory() as root:
            output = self.export_copy(Path(root), ["7", "15.43", "163.75", "1650", "16500", "164999.50"])
            result = load_workbook(output, data_only=True)
            try:
                self.assertEqual([result.active[f"I{row}"].value for row in range(2, 8)],
                                 [5.6, 12.34, 130, 1300, 13000, 131000])
                self.assertAlmostEqual(result.active["I8"].value, 145447.94)
            finally:
                result.close()

    def test_completion_rate_uses_written_budget_and_stays_blank_at_zero(self):
        for has_completion in (True, False):
            with self.subTest(has_completion=has_completion), TemporaryDirectory() as root:
                output = self.export_copy(Path(root), ["163.75", "0"], has_completion=has_completion)
                result = load_workbook(output)
                calculated = load_workbook(output, data_only=True)
                try:
                    self.assertEqual(result.active["J1"].value, "月收入完成率")
                    self.assertEqual(result.active["J2"].data_type, "f")
                    self.assertEqual(result.active["J2"].number_format, "0.00%")
                    self.assertAlmostEqual(calculated.active["J2"].value, 163.75 / 130)
                    self.assertIn(calculated.active["J3"].value, (None, ""))
                    self.assertAlmostEqual(calculated.active["J4"].value, 163.75 / 130)
                finally:
                    calculated.close()
                    result.close()
