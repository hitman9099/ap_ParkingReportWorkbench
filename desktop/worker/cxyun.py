"""Authorized reporting from the Wisdom Parking portal."""

from collections import Counter
from contextlib import contextmanager
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation
from email.utils import parsedate_to_datetime
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
from time import monotonic, sleep
from time import time as wall_time
from unicodedata import normalize
from urllib.parse import urlsplit

from openpyxl import Workbook
from patchright.sync_api import Error as BrowserError
from scrapling.fetchers import StealthySession

from parking_batch_report import cell
from parking_export import CHINA_TIME, RequestCounts
from parking_scrapling_session import LOGIN_BUTTON, MANUAL_LOGIN_TIMEOUT_MS, LoginRequiredError, restore_tab_session
from parking_workbook import validate_export
from session import load_snapshot, save_snapshot


PROVIDER = "cxyun"
ORIGIN = "https://ykt.cxyun.net.cn"
HOST = "ykt.cxyun.net.cn"
LOCAL_HANDOFF = ORIGIN + "/__anping_local_session__"
CATALOG = "/api/updown/baseSelect/searchLoginPark"
GATES = "/api/updown/baseParkGate/getSelectInParkGate"
VEHICLES = "/api/updown/static/searchPageInOutRecords"
DAILY_FEES = "/api/updown/staticSum/getNormalData"
PAGE_SIZE = 100
MAX_PAGES = 1000
MIN_QUERY_INTERVAL = 2
RECOVERY_INTERVAL = 5
MAX_RETRIES = 3
FIRST_COOLDOWN = 60
TASK_COOLDOWN = 300
VEHICLE_DAYS = 16
FEE_DAYS = 32
HEADERS = ("所属车场", "状态", "车牌号", "入场通道", "入场时间", "出场通道", "出场时间", "停车时长", "订单号")


class PortalBusy(ValueError):
    def __init__(self, retry_after=0):
        super().__init__("智慧停车提示操作频繁，请稍后重试。")
        self.retry_after = retry_after


class ReportCooldown(RuntimeError):
    def __init__(self, until, detail=""):
        self.until = until
        ready_at = datetime.fromtimestamp(until, CHINA_TIME).strftime("%m-%d %H:%M:%S")
        super().__init__(f"{detail}智慧停车报表查询已暂停。请在北京时间 {ready_at} 后继续未完成项。")


def retry_delay(header):
    if not header:
        return 0
    if header.isascii() and header.isdigit():
        return int(header) if len(header) <= 9 else 0
    try:
        when = parsedate_to_datetime(header)
        if when.tzinfo is None:
            when = when.replace(tzinfo=timezone.utc)
        return max(0, when.timestamp() - wall_time())
    except (OverflowError, ValueError):
        return 0


def name_key(value):
    return "".join(normalize("NFKC", str(value or "")).split())


def periods(start, end, limit):
    while start <= end:
        last = start + timedelta(days=min(limit - 1, (end - start).days))
        yield start, last
        if last == end:
            break
        start = last + timedelta(days=1)


def require_origin(page):
    url = urlsplit(page.url)
    if url.scheme != "https" or url.hostname != HOST or url.port not in (None, 443):
        raise LoginRequiredError("智慧停车跳转到非预期的页面，请检查平台地址。")


@contextmanager
def browser_session(browser, snapshot=None, *, headless=True, on_context=None):
    snapshot = snapshot or {}
    options = dict(headless=headless, max_pages=1, locale="zh-CN",
                   timezone_id="Asia/Shanghai", solve_cloudflare=False,
                   additional_args={"ignore_https_errors": False, "accept_downloads": False})
    if browser:
        options["executable_path"] = str(browser)
    with StealthySession(**options) as session:
        context = session.context
        if on_context:
            on_context(context)
        if snapshot.get("state"):
            context.set_storage_state(snapshot["state"])
        page = context.pages[0] if context.pages else context.new_page()
        tab = snapshot.get("tab") or []
        if tab:
            restore_tab_session(page, tab, handoff=LOCAL_HANDOFF, check_origin=require_origin)
        page.goto(ORIGIN + "/#/login", wait_until="domcontentloaded", timeout=30_000)
        require_origin(page)
        yield context, page


def snapshot_session(context, page):
    require_origin(page)
    state = context.storage_state(indexed_db=True)
    cookies = [cookie for cookie in state["cookies"] if cookie["domain"].lstrip(".") in {HOST, "cxyun.net.cn"}]
    origins = [item for item in state["origins"] if item["origin"] == ORIGIN]
    return {"state": {"cookies": cookies, "origins": origins},
            "tab": page.evaluate("() => Object.entries(sessionStorage)")}


def request_data(page, path, params):
    require_origin(page)
    limited = []

    def observe(response):
        if response.status == 429 and response.url.partition("?")[0] == ORIGIN + path:
            limited.append(response.headers.get("retry-after"))

    # Use the HTTPS portal's own Axios client and normal authenticated GET contract.
    page.on("response", observe)
    try:
        reply = page.evaluate("""async ({path, params, origin}) => {
          if (location.origin !== origin || !window.axios) return {status: 0, unavailable: true};
          try {
            const reply = await window.axios.get(origin + path, {
              params, timeout: 16000, signal: AbortSignal.timeout(16000)
            });
            const body = reply.data;
            const code = body?.code;
            const busy = typeof body?.msg === 'string' && /操作频繁|请求频繁/.test(body.msg);
            return {status: reply.status, code, busy, success: body?.success === true, data: body?.data};
          } catch (error) {
            return {status: error.response?.status || error.status || 0};
          }
        }""", {"path": path, "params": params, "origin": ORIGIN}, isolated_context=False)
    finally:
        page.remove_listener("response", observe)
    if limited:
        raise PortalBusy(max(map(retry_delay, limited)))
    if reply["status"] == 401 or str(reply.get("code")) == "401" or urlsplit(page.url).fragment.startswith("/login"):
        raise LoginRequiredError("智慧停车会话未通过验证，请通过客户端的验证按钮登录。")
    if reply["status"] == 403 or str(reply.get("code")) == "403":
        raise ValueError("当前智慧停车账号没有该报表或车场的查询权限。")
    if reply["status"] == 429 or reply.get("busy"):
        raise PortalBusy()
    if reply.get("unavailable"):
        raise ValueError("智慧停车页面未加载查询组件，请检查网络后重试。")
    if reply["status"] == 0:
        raise ValueError("智慧停车查询未在 16 秒内得到可用响应。")
    if reply["status"] != 200 or not reply.get("success"):
        code = str(reply.get("code"))
        detail = f"，业务码 {code}" if code.isascii() and code.isdigit() else ""
        raise ValueError(f"智慧停车未返回成功的查询结果（HTTP {reply['status']}{detail}）。")
    return reply.get("data")


class ReportRequests:
    def __init__(self, page, check, notice, save_cooldown):
        self.page = page
        self.check = check
        self.notice = notice
        self.save_cooldown = save_cooldown
        self.calls = Counter()
        self.rate_limits = 0
        self.interval = MIN_QUERY_INTERVAL
        self.next_query = 0
        self.paused_until = 0

    def wait(self, until):
        self.check()
        while (remaining := until - monotonic()) > 0:
            sleep(min(remaining, 0.25))
            self.check()

    def get(self, path, params):
        if self.paused_until:
            raise ReportCooldown(self.paused_until)
        for _ in range(MAX_RETRIES + 1):
            try:
                return self.send(path, params)
            except PortalBusy as error:
                self.rate_limits += 1
                if self.rate_limits > MAX_RETRIES or error.retry_after > FIRST_COOLDOWN:
                    exhausted = self.rate_limits > MAX_RETRIES
                    delay = max(TASK_COOLDOWN if exhausted else FIRST_COOLDOWN, error.retry_after)
                    self.paused_until = wall_time() + delay
                    self.save_cooldown(self.paused_until)
                    detail = f"智慧停车报表查询限流，已用完 {MAX_RETRIES} 次重试。" if exhausted else ""
                    raise ReportCooldown(self.paused_until, detail) from None
                delay = FIRST_COOLDOWN
                self.save_cooldown(wall_time() + delay)
                self.notice(f"智慧停车提示操作频繁，暂停 {delay} 秒后重试当前请求"
                            f"（第 {self.rate_limits}/{MAX_RETRIES} 次）。")
                self.interval = RECOVERY_INTERVAL
                self.wait(monotonic() + delay)

    def send(self, path, params):
        self.wait(self.next_query)
        self.calls[path.rsplit("/", 1)[-1]] += 1
        try:
            return request_data(self.page, path, params)
        finally:
            self.next_query = monotonic() + self.interval


def wait_for_menu(page, *, interactive=False):
    menu = page.get_by_text("车场管理", exact=True).filter(visible=True)
    if interactive:
        try:
            menu.first.wait_for(timeout=MANUAL_LOGIN_TIMEOUT_MS)
        except BrowserError:
            raise LoginRequiredError("智慧停车授权窗口已关闭或等待超时。") from None
    else:
        login = page.get_by_role("button", name=LOGIN_BUTTON).filter(visible=True)
        try:
            menu.or_(login).first.wait_for(timeout=20_000)
            if not menu.first.is_visible() and urlsplit(page.url).fragment.startswith("/login"):
                menu.first.wait_for(timeout=3_000)
        except BrowserError:
            raise LoginRequiredError("智慧停车未确认已登录，请重新验证浏览器会话。") from None
    require_origin(page)


def catalog(page, get=None):
    wait_for_menu(page)
    company = page.evaluate("""() => {
      const key = 'avue-switch-companyid-store';
      try { return JSON.parse(sessionStorage.getItem(key) || localStorage.getItem(key))?.content || ''; }
      catch { return ''; }
    }""")
    data = get(CATALOG, {"companyId": company}) if get else request_data(page, CATALOG, {"companyId": company})
    return options_list(data, "所属车场")


def verify(profile, browser, interactive, on_interactive):
    saved = load_snapshot(profile)
    try:
        if not saved:
            raise LoginRequiredError("智慧停车需要首次登录验证。")
        with browser_session(browser, saved) as (context, page):
            catalog(page)
            save_snapshot(profile, snapshot_session(context, page))
    except LoginRequiredError:
        if not interactive:
            raise
        on_interactive()
        with browser_session(browser, headless=False) as (context, page):
            wait_for_menu(page, interactive=True)
            saved = snapshot_session(context, page)
            save_snapshot(profile, saved)
        with browser_session(browser, saved) as (context, page):
            catalog(page)
            save_snapshot(profile, snapshot_session(context, page))


def options_list(data, label):
    if not isinstance(data, list) or any(not isinstance(item, dict) for item in data):
        raise ValueError(f"智慧停车的{label}选项响应格式不符。")
    options = {}
    for item in data:
        key, name = str(item.get("value") or "").strip(), str(item.get("label") or "").strip()
        if not key or not name or (key in options and name != options[key]):
            raise ValueError(f"智慧停车的{label}选项缺失标识或存在冲突。")
        options[key] = name
    return options


def match_park(options, name):
    matches = [(key, label) for key, label in options.items() if name_key(label) == name_key(name)]
    if len(matches) != 1:
        reason = "没有同名车场" if not matches else f"有 {len(matches)} 个同名车场"
        raise ValueError(f"当前智慧停车账号可查的所属车场中{reason}，无法唯一确认地块。")
    return matches[0]


def _whole(value):
    if type(value) is int and value >= 0:
        return value
    if isinstance(value, str) and value.isascii() and value.isdigit():
        return int(value)
    raise ValueError("智慧停车未返回可核对的查询总条数。")


def _stamp(value):
    try:
        result = datetime.fromisoformat(str(value))
    except ValueError:
        raise ValueError("智慧停车车辆记录存在缺失或无效的入场时间。") from None
    if result.tzinfo is not None:
        raise ValueError("智慧停车车辆记录的入场时间格式与页面不符。")
    return result


def _vehicle_row(record, park, park_id, gate, gate_id, start, end, gate_label):
    if not isinstance(record, dict):
        raise ValueError("智慧停车车辆记录的响应格式不符。")
    entered = _stamp(record.get("entranceTime"))
    if not start.date() <= entered.date() <= end.date():
        raise ValueError("智慧停车车辆记录的入场时间超出当前查询分段。")
    if gate_label != gate and record.get("inGateId") in (None, ""):
        raise ValueError("智慧停车存在同名入场通道，返回记录缺少可核验的通道编码。")
    for actual, expected, label in ((record.get("parkId"), park_id, "车场编码"),
                                    (record.get("inGateId"), gate_id, "入场通道编码"),
                                    (name_key(record.get("parkName")), name_key(park), "车场名称"),
                                    (name_key(record.get("inGateName")), name_key(gate), "入场通道名称")):
        if actual not in (None, "") and str(actual) != expected:
            raise ValueError(f"智慧停车车辆记录的{label}与查询条件不符。")
    record_id = str(record.get("recordId") or "")
    if not record_id or str(record.get("isExit")) not in {"0", "1"}:
        raise ValueError("智慧停车车辆记录缺少唯一记录号或是否出场字段。")
    state = "出场" if str(record["isExit"]) == "1" else "入场"
    return (park, state, record.get("plateNumber"), gate_label, entered, record.get("outGateName"),
            record.get("exitTime"), record.get("stopTime"), f"CXYUN-{record_id}")


def read_vehicle_period(get, park, park_id, gate, gate_id, first, last, append, seen, check, *, gate_label=None):
    start = datetime.combine(first, datetime.min.time())
    end = datetime.combine(last, datetime.max.time().replace(microsecond=0))
    limits = [start.isoformat(" "), end.isoformat(" ")]
    params = {"parkId": park_id, "inGateId": gate_id, "searchTimeType": 1,
              "startTime": limits[0], "endTime": limits[1], "isExit": ""}
    total = None
    written = 0
    for page in range(1, MAX_PAGES + 1):
        check()
        payload = get(VEHICLES, dict(params, current=page, size=PAGE_SIZE))
        if not isinstance(payload, dict) or not isinstance(payload.get("records"), list):
            raise ValueError("智慧停车车辆进出记录未返回分页明细。")
        records = payload["records"]
        observed = _whole(payload.get("total"))
        if total is None:
            total = observed
        if total != observed or len(records) > min(PAGE_SIZE, total - written):
            raise ValueError("智慧停车分页的总条数或页大小不一致，需重新查询该通道。")
        for record in records:
            row = _vehicle_row(record, park, park_id, gate, gate_id, start, end, gate_label or gate)
            if row[-1] in seen:
                raise ValueError("智慧停车同一通道返回重复记录号，需重新查询该通道。")
            seen.add(row[-1])
            append(row)
        written += len(records)
        if written == total:
            return {"start": str(first), "end": str(last), "records": written, "requests": page}
        if not records:
            break
    raise ValueError(f"智慧停车分页未覆盖全部记录，实际取得 {written} / {total} 条。")


def read_fee_period(get, park, park_id, first, last):
    data = get(DAILY_FEES, {"parkId": park_id, "beginTime": str(first), "endTime": str(last)})
    if not isinstance(data, list):
        raise ValueError("智慧停车收费日报未返回可核对的每日实收明细。")
    days = set()
    total = Decimal(0)
    for row in data:
        try:
            if name_key(row["parkName"]) != name_key(park):
                raise ValueError
            day = date.fromisoformat(str(row["staticDate"]))
            if not first <= day <= last or day in days:
                raise ValueError
            amount = Decimal(str(row["realPay"]))
            if not amount.is_finite() or amount != amount.quantize(Decimal("0.01")):
                raise ValueError
        except (KeyError, TypeError, ValueError, InvalidOperation):
            raise ValueError("智慧停车收费日报包含错车场、重复或超范围日期，或实收金额无效。") from None
        days.add(day)
        total += amount
    return {"start": str(first), "end": str(last), "days": len(days), "amount": str(total)}


def raw_channel(get, folder, park, park_id, gate, gate_id, start, end, check, observed, *, gate_label):
    output = folder / "智慧停车"
    output.mkdir(parents=True, exist_ok=True)
    key = sha256(f"{park_id}/{gate_id}".encode()).hexdigest()[:20]
    filename = f"智慧停车_{key}_{start}_{end}.xlsx"
    workbook = Workbook(write_only=True)
    sheet = workbook.create_sheet("车辆进出记录")
    start_stamp, end_stamp = f"{start} 00:00:00", f"{end} 23:59:59"
    sheet.append([f"车辆进出记录{start_stamp}至{end_stamp}"])
    sheet.append([cell(sheet, park)])
    sheet.append(["来源：智慧停车 → 报表查询 → 车辆进出记录"])
    sheet.append(HEADERS)
    receipts = []
    seen = set()
    with TemporaryDirectory(dir=output) as staging:
        try:
            for first, last in periods(start, end, VEHICLE_DAYS):
                observed(first, last)
                receipt = read_vehicle_period(get, park, park_id, gate, gate_id, first, last,
                                              lambda row: sheet.append([cell(sheet, value) for value in row]),
                                              seen, check, gate_label=gate_label)
                receipts.append(receipt)
        finally:
            temporary = Path(staging) / filename
            workbook.save(temporary)
        total = sum(item["records"] for item in receipts)
        validate_export(temporary, project=park, start=start_stamp, end=end_stamp, status=None,
                        entry_channel=gate_label, expected_rows=total, time_basis="entry")
        target = output / filename
        temporary.replace(target)
    return {"channel": gate_label, "channel_id": gate_id, "state": "exported" if total else "empty",
            "expected_rows": total, "exported_rows": total, "segments": receipts,
            "file": str(target.relative_to(folder.parent))}


def reusable_lane(lane, args, park, label):
    if (lane.get("state") not in {"exported", "empty"} or lane.get("channel") != label
            or not lane.get("file") or not lane.get("segments")):
        return False
    path = (args.output_dir.parent / lane["file"]).resolve()
    if not path.is_relative_to((args.output_dir / "智慧停车").resolve()) or not path.is_file():
        return False
    try:
        windows = [(row["start"], row["end"]) for row in lane["segments"]]
        expected = [(str(first), str(last)) for first, last in periods(args.start, args.end, VEHICLE_DAYS)]
        return (windows == expected
                and sum(row["records"] for row in lane["segments"]) == lane["expected_rows"]
                and validate_export(
                    path, project=park, start=f"{args.start} 00:00:00", end=f"{args.end} 23:59:59",
                    status=None, entry_channel=label, expected_rows=lane["expected_rows"], time_basis="entry",
                ).row_count == lane["expected_rows"])
    except (KeyError, TypeError, OSError, ValueError):
        return False


def reusable_park(entry, args):
    channels = entry.get("channels")
    return bool(channels) and all(
        reusable_lane(lane, args, entry["matched_name"], lane["channel"]) for lane in channels
    )


def process_park(get, catalog_options, entry, args, publish, check, error_message):
    name = entry["source_name"]
    check()
    try:
        park_id, park = match_park(catalog_options, name)
    except ValueError as error:
        entry.update(state="missing", matched_name="", project_code="", channels=[], note=str(error))
        if "billing" in entry:
            entry["billing"] = {"state": "pending"}
        publish("project", entry["note"])
        return

    project_code = f"CXYUN-{park_id}"
    same_park = entry.get("project_code") == project_code and entry.get("matched_name") == park
    old = {lane["channel_id"]: lane for lane in entry["channels"]} if same_park else {}
    billing = entry.get("billing", {})
    if "billing" in entry and not same_park:
        entry["billing"] = billing = {"state": "pending"}
    entry.update(matched_name=park, project_code=project_code, match_method="智慧停车车场名称",
                 query=name, state="matched", note="智慧停车按入场时间查询。")
    publish("project", "已确认智慧停车所属车场。")
    try:
        choices = options_list(get(GATES, {"parkId": park_id}), "入场通道")
        if not choices:
            entry.update(state="no_channels", channels=[], note="智慧停车未返回可选的入场通道。")
        else:
            duplicate_labels = Counter(choices.values())
            channels = []
            for key, label in choices.items():
                display = label if duplicate_labels[label] == 1 else f"{label}（通道编号 {key}）"
                channels.append((key, label, display))
            entry["channels"] = [old[key] if reusable_lane(old.get(key, {}), args, park, display) else
                                 {"channel": display, "channel_id": key, "state": "unattempted"}
                                 for key, _, display in channels]
            publish("query", f"智慧停车发现 {len(choices)} 个可选入场通道。")
            for index, (key, label, display) in enumerate(channels):
                check()
                lane = entry["channels"][index]
                if lane["state"] in {"exported", "empty"}:
                    continue
                try:
                    entry["channels"][index] = raw_channel(
                        get, args.output_dir, park, park_id, label, key, args.start, args.end, check,
                        lambda first, last: publish("query", f"智慧停车 · {display} · {first} 至 {last}。"),
                        gate_label=display,
                    )
                except (BrowserError, OSError, ValueError) as error:
                    lane.update(state="validation_failed", note=error_message(error))
                lane = entry["channels"][index]
                publish("verifying", f"智慧停车 · {display} · " + (
                    lane["note"] if lane["state"] == "validation_failed" else
                    f"已核对 {lane['expected_rows']:,} 条。"
                ))
            states = {lane["state"] for lane in entry["channels"]}
            entry["state"] = ("empty" if states == {"empty"} else "exported"
                              if states <= {"empty", "exported"} else "validation_failed")
    except (BrowserError, OSError, ValueError) as error:
        entry.update(state="export_failed", note=error_message(error))
    publish("verifying", entry["note"])

    if "billing" not in entry or billing.get("state") == "verified":
        return
    segments = {(row["start"], row["end"]): row for row in billing.get("segments", [])}
    bill = entry["billing"] = {"state": "pending", "segments": []}
    for first, last in periods(args.start, args.end, FEE_DAYS):
        check()
        try:
            key = (str(first), str(last))
            segment = segments.get(key) or read_fee_period(get, park, park_id, first, last)
            bill["segments"].append(segment)
            publish("billing", f"智慧停车收费日报 · {first} 至 {last} · 实收 {segment['amount']} 元。")
        except (BrowserError, OSError, ValueError) as error:
            bill.update(state="failed", note=f"智慧停车收费日报 {first} 至 {last} · {error_message(error)}")
            publish("billing", bill["note"])
            return
    bill.update(state="verified", amount=str(sum(Decimal(row["amount"]) for row in bill["segments"])))
    publish("billing", f"智慧停车收费日报实收合计 {bill['amount']} 元。")


class PortalCounts(RequestCounts):
    def start(self, request):
        if request.url == LOCAL_HANDOFF or urlsplit(request.url).hostname != HOST:
            return
        self.total += 1
        self.pending.add(request)
        self.peak = max(self.peak, len(self.pending))
        if request.resource_type in {"xhr", "fetch"}:
            self.api += 1
            self.pending_api.add(request)
            self.api_peak = max(self.api_peak, len(self.pending_api))

    def result(self, started, queries):
        return {"http": self.total, "httpPeak": self.peak, "api": self.api, "apiPeak": self.api_peak,
                "elapsedSeconds": round(monotonic() - started, 1), "reportQueries": dict(queries)}
