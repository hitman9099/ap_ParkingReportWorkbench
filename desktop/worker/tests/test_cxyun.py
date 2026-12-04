"""Offline checks for the second platform's date windows and ledger calculations."""

from datetime import date
from decimal import Decimal
import json
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest import TestCase, main
from unittest.mock import Mock, patch

from openpyxl import Workbook, load_workbook
from patchright.sync_api import TimeoutError as BrowserTimeout

WORKER = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(WORKER), str(WORKER.parents[1])]

import cxyun
from ledger import write_ledger
from parking_batch import save_manifest
from parking_channel_report import build_report
from main import export_cxyun, manifest_issues, run, save_cxyun_cooldown


START = date(2026, 10, 21)
END = date(2026, 11, 20)
PARK = "北街建行门前路外停车场"
PRIMARY = "示例利民停车场"
GATE = "入口"


def record(row_id, entered, duration, *, state=1, gate=GATE):
    return {"recordId": row_id, "isExit": state, "plateNumber": "合成车牌",
            "entranceTime": entered, "exitTime": "2026-11-25 01:00:00" if state else None,
            "stopTime": duration, "parkId": "123", "parkName": PARK, "inGateName": gate}


def make_request(folder, names, **settings):
    ledger = folder / "台账.xlsx"
    workbook = Workbook()
    workbook.active.append(["地块名称", "月总停车时长（小时）"])
    for name in names:
        workbook.active.append([name, None])
    workbook.save(ledger)
    output = folder / "结果"
    output.mkdir()
    request = folder / "请求.json"
    request.write_text(json.dumps({
        "ledger": str(ledger), "outputDir": str(output), "profile": str(folder / "browser"),
        "start": str(START), "end": str(END), "workers": 1, **settings,
    }), encoding="utf-8")
    return request, output


class TestSecondPortal(TestCase):
    def test_worker_queries_configured_parks_on_both_platforms(self):
        with TemporaryDirectory() as root:
            names = [PARK, PRIMARY, "仅补查车场", "已取得部分数据车场"]
            request, output = make_request(Path(root), names)
            phases = []
            verified_zero = {"channel": GATE, "channel_id": "9", "state": "empty", "expected_rows": 0}

            def primary(events, profile, browser, entries, indices, *args):
                phases.append(("利民", [entries[i]["source_name"] for i in indices]))
                entries[0].update(state="empty", matched_name=PARK, project_code="1", channels=[verified_zero])
                entries[1].update(state="empty", matched_name=PRIMARY, project_code="2", channels=[verified_zero])
                entries[2].update(state="missing", note="利民目录无结果")
                entries[3].update(state="export_failed", matched_name=names[3], project_code="3",
                                  channels=[verified_zero, {"channel": "东门", "state": "export_failed"}])
                return {}

            def secondary(events, profile, browser, entries, indices, args, *_):
                phases.append(("智慧停车", [entries[i]["source_name"] for i in indices]))
                for index in indices:
                    def get(path, params):
                        if params["startTime"].startswith(str(START)):
                            return {"total": 1, "records": [record(1, f"{START} 10:00:00", "1时")]}
                        return {"total": 0, "records": []}
                    lane = cxyun.raw_channel(get, args.output_dir, PARK, "123", GATE, "G1", START, END,
                                             lambda: None, lambda *_: None, gate_label=GATE)
                    entries[index]["wisdom_result"].update(state="exported", matched_name=PARK,
                                                           project_code="CXYUN-123", channels=[lane])
                return {}

            with patch("main.export_with_sessions", primary), patch("main.export_cxyun", secondary):
                self.assertEqual(run(Mock(), request), 0)
            self.assertEqual(phases, [("利民", names), ("智慧停车", [PARK])])
            report = json.loads((output / "任务结果.json").read_text(encoding="utf-8"))
            self.assertEqual(report["records"], 0)
            book = load_workbook(report["summaryPath"], read_only=True)
            try:
                self.assertIn("智慧停车通道核对", book.sheetnames)
                self.assertEqual(len(list(book["智慧停车车辆明细01"].values)), 2)
                data = list(book["车场与通道核对"].values)[5:]
                self.assertEqual(next(row[5] for row in data if row[1] == PARK), "1")
            finally:
                book.close()

    def test_manual_reporting_stays_on_primary_even_with_old_wisdom_results(self):
        with TemporaryDirectory() as root:
            request, output = make_request(Path(root), [PARK], wisdom={"manual": True, "sites": [PARK]})
            from parking_channel_batch import scope
            args = SimpleNamespace(start=START, end=END, business="operated")
            save_manifest(output / "入场通道导出进度.json", [{
                "source_name": PARK, "provider": "cxyun", "state": "rate_limited", "channels": [],
                "project_code": "", "matched_name": "", "primary_result": {"state": "missing"},
            }], scope(args))

            def primary(events, profile, browser, entries, indices, *args):
                self.assertEqual(indices, [0])
                self.assertNotIn("provider", entries[0])

            with (patch("main.export_with_sessions", primary), patch("main.export_cxyun", return_value={}) as secondary):
                self.assertEqual(run(Mock(), request), 0)
            secondary.assert_not_called()

    def test_primary_startup_error_keeps_partial_metrics_without_global_fallback(self):
        with TemporaryDirectory() as root:
            request, output = make_request(Path(root), [PRIMARY, "仅查利民的车场"])
            with (patch("main.open_session", side_effect=BrowserTimeout("模拟利民启动超时")),
                  patch("main.export_cxyun") as secondary):
                self.assertEqual(run(Mock(), request), 2)
            secondary.assert_not_called()
            stats = json.loads((output / "请求统计.json").read_text(encoding="utf-8"))
            self.assertEqual(stats["primary"]["http"], 0)
            self.assertEqual(stats["primary"]["api"], 0)
            result = json.loads((output / "任务结果.json").read_text(encoding="utf-8"))
            self.assertTrue(any(issue["name"] == "利民停车平台导出" for issue in result["issues"]))

    def test_wisdom_exhaustion_reports_last_error_and_continues(self):
        with TemporaryDirectory() as root:
            folder = Path(root)
            args = SimpleNamespace(start=START, end=END, business="operated")
            names = [PARK, "下一车场"]
            entries = [{"source_name": name, "provider": cxyun.PROVIDER,
                        "state": "unattempted", "channels": []} for name in names]
            attempts = []

            def process(get, catalog, entry, *args):
                attempts.append(entry["source_name"])
                if entry["source_name"] == PARK:
                    entry.update(state="export_failed", note="合成超时")
                else:
                    entry.update(state="empty")

            class Session:
                def __enter__(self):
                    return object(), object()

                def __exit__(self, *_):
                    pass

            with (patch("main.load_snapshot", return_value={"state": {}}), patch("main.save_snapshot"),
                  patch.object(cxyun, "browser_session", return_value=Session()),
                  patch.object(cxyun, "catalog", return_value={}), patch.object(cxyun, "snapshot_session"),
                  patch.object(cxyun, "process_park", process)):
                export_cxyun(Mock(), folder / "browser", None, entries, [0, 1], args, folder / "进度.json",
                             folder / ".cancel")
            self.assertEqual(attempts, [PARK] * 4 + [names[1]])
            issue = manifest_issues(entries)[0]
            self.assertIn("重试 3 次", issue["reason"])
            self.assertIn("合成超时", issue["reason"])

    def test_date_windows(self):
        self.assertEqual(list(cxyun.periods(START, END, 16)), [
            (START, date(2026, 11, 5)), (date(2026, 11, 6), END),
        ])
        self.assertEqual(list(cxyun.periods(START, date(2026, 11, 22), 32)), [
            (START, date(2026, 11, 21)), (date(2026, 11, 22), date(2026, 11, 22)),
        ])
        self.assertEqual(list(cxyun.periods(START, START, 16)), [(START, START)])

    def test_vehicle_pages_and_validation(self):
        params_seen = []
        rows = []

        def get(path, params):
            self.assertEqual(path, cxyun.VEHICLES)
            params_seen.append(params)
            return {"total": 2, "records": [record(params["current"], "2026-10-21 00:00:00", "5分")]}

        result = cxyun.read_vehicle_period(get, PARK, "123", GATE, "G1", START, START, rows.append, set(), lambda: None)
        self.assertEqual(result, {"start": str(START), "end": str(START), "records": 2, "requests": 2})
        self.assertEqual([p["current"] for p in params_seen], [1, 2])
        self.assertTrue(all(p["searchTimeType"] == 1 and p["isExit"] == "" and p["inGateId"] == "G1" for p in params_seen))
        self.assertEqual(params_seen[0]["endTime"], "2026-10-21 23:59:59")
        for invalid in (record(1, "2026-10-20 23:59:59", "5分"), record(1, "2026-10-21 08:00:00", "5分", gate="另一入口")):
            with self.assertRaises(ValueError):
                cxyun.read_vehicle_period(lambda *_: {"total": 1, "records": [invalid]},
                                           PARK, "123", GATE, "G1", START, START, rows.append, set(), lambda: None)
        with self.assertRaisesRegex(ValueError, "重复记录号"):
            cxyun.read_vehicle_period(
                lambda *_: {"total": 2, "records": [record(1, "2026-10-21 08:00:00", "5分")]},
                PARK, "123", GATE, "G1", START, START, rows.append, set(), lambda: None)

    def test_fee_income_field(self):
        fee = {"parkName": PARK, "staticDate": str(END), "realPay": "1269.00",
               "shouldPay": "1390.50", "onlineAmount": "1261.00"}

        def get(path, params):
            self.assertEqual(path, cxyun.DAILY_FEES)
            self.assertEqual(params, {"parkId": "123", "beginTime": str(START), "endTime": str(END)})
            return [fee]

        self.assertEqual(cxyun.read_fee_period(get, PARK, "123", START, END)["amount"], "1269.00")
        self.assertEqual(cxyun.read_fee_period(lambda *_: [], PARK, "123", START, END)["amount"], "0")
        with self.assertRaisesRegex(ValueError, "重复"):
            cxyun.read_fee_period(lambda *_: [fee, fee], PARK, "123", START, END)

    def test_busy_retries_are_bounded(self):
        messages = []
        cooldowns = []
        requests = cxyun.ReportRequests(None, lambda: None, messages.append, cooldowns.append)
        replies = [cxyun.PortalBusy() for _ in range(4)]
        with patch.object(cxyun, "wall_time", return_value=1_800_000_000), \
                patch.object(requests, "wait"), patch.object(cxyun, "request_data", side_effect=replies) as send:
            with self.assertRaises(cxyun.ReportCooldown):
                requests.get(cxyun.VEHICLES, {"current": 1})
            self.assertEqual(requests.interval, 5)
            with self.assertRaises(cxyun.ReportCooldown):
                requests.get(cxyun.DAILY_FEES, {})
        self.assertEqual(send.call_count, 4)
        self.assertEqual(cooldowns, [1_800_000_060] * 3 + [1_800_000_300])
        self.assertEqual(len(messages), 3)

    def test_platform_retry_after_suspends_without_requesting_another_page(self):
        cooldowns = []
        requests = cxyun.ReportRequests(None, lambda: None, self.fail, cooldowns.append)
        with patch.object(cxyun, "wall_time", return_value=1_800_000_000), \
                patch.object(cxyun, "request_data", side_effect=cxyun.PortalBusy(600)) as send:
            with self.assertRaises(cxyun.ReportCooldown):
                requests.get(cxyun.VEHICLES, {"current": 1})
        self.assertEqual(send.call_count, 1)
        self.assertEqual(cooldowns, [1_800_000_600])

    def test_report_spacing_starts_after_response(self):
        requests = cxyun.ReportRequests(None, lambda: None, self.fail, self.fail)
        with patch.object(requests, "wait") as wait, \
                patch.object(cxyun, "monotonic", side_effect=[17, 22]), \
                patch.object(cxyun, "request_data", return_value=[]):
            requests.get(cxyun.CATALOG, {})
            requests.get(cxyun.GATES, {"parkId": "123"})
        self.assertEqual([call.args[0] for call in wait.call_args_list], [0, 19])

    def test_resuming_during_cooldown_makes_no_http_requests(self):
        with TemporaryDirectory() as root:
            folder = Path(root)
            profile = folder / "browser"
            secondary = profile / cxyun.PROVIDER
            secondary.mkdir(parents=True)
            until = 1_800_000_300
            save_cxyun_cooldown(secondary, until)
            names = [PARK, "通州区梨园中路路外停车场"]
            entries = [{"source_name": name, "provider": cxyun.PROVIDER,
                        "state": "unattempted", "channels": []} for name in names]
            entries[1].update(state="validation_failed", matched_name=names[1], project_code="CXYUN-123",
                              channels=[{"channel": GATE, "state": "validation_failed", "note": "上次失败"}])
            args = SimpleNamespace(start=START, end=END, business="operated")
            manifest = folder / "进度.json"
            with patch("main.wall_time", return_value=1_800_000_000), \
                    patch.object(cxyun, "browser_session") as browser:
                stats = export_cxyun(Mock(), profile, None, entries, [0, 1], args,
                                     manifest, folder / ".cancel")
            browser.assert_not_called()
            self.assertEqual(stats["http"], 0)
            self.assertEqual(stats["pausedUntil"], until)
            self.assertTrue(all(entry["state"] == "rate_limited" for entry in entries))
            self.assertTrue(all("北京时间" in issue["reason"] for issue in manifest_issues(entries)))
            totals = build_report(manifest, folder / "通道汇总.xlsx", START, END)
            self.assertEqual(totals["pending_channels"], 1)
            self.assertEqual(totals["failed_channels"], 0)

    def test_resumption_and_mixed_ledger(self):
        with TemporaryDirectory() as root:
            folder = Path(root)
            args = SimpleNamespace(output_dir=folder / "原始报表", start=START, end=END)
            entry = {"source_name": PARK, "provider": cxyun.PROVIDER, "state": "unattempted",
                     "channels": [], "billing": {"state": "pending"}}
            calls = []
            failed = {"G2"}

            def get(path, params):
                calls.append(path)
                if path == cxyun.GATES:
                    return [{"value": "G1", "label": GATE}, {"value": "G2", "label": "东门"}]
                if path == cxyun.DAILY_FEES:
                    return [{"parkName": PARK, "staticDate": str(END), "realPay": "1269"}]
                gate = params["inGateId"]
                if gate in failed:
                    raise ValueError("第二通道暂不可用")
                if not params["startTime"].startswith(str(START)) or gate == "G2":
                    return {"total": 0, "records": []}
                return {"total": 2, "records": [
                    record(1, "2026-10-21 10:00:00", "1时30分"),
                    record(2, "2026-10-21 15:05:00", "5分", state=0),
                ]}

            for _ in range(2):
                cxyun.process_park(get, {"123": PARK}, entry, args, lambda *_: None, lambda: None, str)
                if failed:
                    self.assertEqual(entry["state"], "validation_failed")
                    self.assertEqual(entry["billing"]["state"], "verified")
                    failed.clear()
            self.assertEqual(entry["state"], "exported")
            self.assertEqual([lane["expected_rows"] for lane in entry["channels"]], [2, 0])
            self.assertEqual(calls.count(cxyun.VEHICLES), 5)
            self.assertEqual(calls.count(cxyun.DAILY_FEES), 1)

            primary = {"source_name": PRIMARY, "matched_name": PRIMARY, "project_code": "001",
                       "state": "empty", "channels": [{"channel": GATE, "channel_id": "9",
                                                      "state": "empty", "expected_rows": 0}]}
            manifest = folder / "进度.json"
            save_manifest(manifest, [entry, primary], {})
            report = folder / "汇总.xlsx"
            measures = build_report(manifest, report, START, END)
            self.assertEqual(measures["merged_rows"], 2)
            self.assertEqual(measures["failed_channels"], 0)

            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["地块名称", "规划车位数", "平均每日停车量（辆）", "月总停车时长（小时）",
                          "月租车辆数（辆，参考）", "泊位利用率", "是否出现过饱和情况",
                          "实际月收入（元）", "预算月收入（元）"])
            sheet.append([PARK, 0, None, None, None, "=D2/30", None, None, None])
            sheet.append([PRIMARY, 1, None, None, None, "=D3/30", None, None, None])
            source = folder / "台账.xlsx"
            workbook.save(source)
            output = folder / "台账副本.xlsx"
            write_ledger(source, report, output, START, END,
                         rents={PARK: (3, Decimal("100"), ""), PRIMARY: (0, Decimal("0"), "")},
                         bills={PARK: entry["billing"], PRIMARY: {"state": "verified", "amount": "0"}})
            result = load_workbook(output)
            try:
                sheet = result.worksheets[0]
                self.assertAlmostEqual(sheet["C2"].value, 95 / 60 / 31)
                self.assertAlmostEqual(sheet["D2"].value, 95 / 60)
                self.assertEqual(sheet["D2"].number_format, "#,##0.00")
                self.assertEqual(sheet["E2"].value, 3)
                self.assertEqual(sheet["F2"].value, "=D2/30")
                self.assertEqual(sheet["G2"].value, "是")
                self.assertEqual(sheet["H2"].value, 1369)
                self.assertEqual(sheet["I2"].value, 1000)
                self.assertEqual(sheet["C3"].value, 0)
                self.assertEqual(sheet["G3"].value, "否")
                self.assertTrue(any(row[0] == "智慧停车分段核对" for row in result["最终汇总"].values))
            finally:
                result.close()

    def test_selected_days_set_average_and_saturation(self):
        start = date(2026, 10, 31)
        for end, days, saturation in ((start, 1, "是"), (date(2026, 11, 2), 3, "否")):
            with self.subTest(end=end), TemporaryDirectory() as root:
                folder = Path(root)
                workbook = Workbook()
                workbook.active.append(["地块名称", "规划车位数", "平均每日停车量（辆）", "月总停车时长（小时）",
                                        "月租车辆数（辆，参考）", "泊位利用率", "是否出现过饱和情况",
                                        "实际月收入（元）", "预算月收入（元）"])
                workbook.active.append([PARK, 1, None, None, None, "=D2/30", None, None, None])
                source = folder / "台账.xlsx"
                workbook.save(source)
                output_dir = folder / "原始报表"

                def get(path, params):
                    self.assertEqual(path, cxyun.VEHICLES)
                    return {"total": 1, "records": [record(1, f"{start} 10:00:00", "1时1分")]}

                lane = cxyun.raw_channel(get, output_dir, PARK, "123", GATE, "G1", start, end,
                                         lambda: None, lambda *_: None, gate_label=GATE)
                manifest = folder / "进度.json"
                save_manifest(manifest, [{"source_name": PARK, "matched_name": PARK, "project_code": "CXYUN-123",
                                          "provider": cxyun.PROVIDER, "state": "exported", "channels": [lane]}], {})
                report = folder / "汇总.xlsx"
                build_report(manifest, report, start, end)
                output = folder / "台账副本.xlsx"
                write_ledger(source, report, output, start, end,
                             rents={PARK: (0, Decimal("0"), "")},
                             bills={PARK: {"state": "verified", "amount": "0"}})
                result = load_workbook(output)
                try:
                    sheet = result.worksheets[0]
                    self.assertAlmostEqual(sheet["C2"].value, 61 / 60 / days)
                    self.assertEqual(sheet["C2"].number_format, "#,##0.00")
                    self.assertEqual(sheet["G2"].value, saturation)
                    self.assertTrue(any(row[:2] == ("统计天数", days) for row in result["最终汇总"].values))
                finally:
                    result.close()


if __name__ == "__main__":
    main()
