"""Read the supplied parking ledger, reconcile exported records and write a reviewed copy."""

from bisect import bisect_left, bisect_right
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from decimal import Decimal, InvalidOperation, ROUND_DOWN, ROUND_HALF_UP
from math import isfinite
from pathlib import Path
from posixpath import join, normpath
import re
from tempfile import TemporaryDirectory
from unicodedata import normalize
from zipfile import ZipFile

from lxml import etree
from openpyxl import load_workbook
from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.utils.datetime import to_excel
from openpyxl.workbook.properties import CalcProperties

from parking_batch_match import match_catalog


REVIEW_SHEETS = ("车场查找与导出", "最终汇总")
NAME_HEADER = "地块名称"
HOURS_HEADER = "月总停车时长(小时)"
HOURS_FORMAT = "#,##0.00"
COUNT_FORMAT = "#,##0"
AVERAGE_HEADER = "平均每日停车量(辆)"
RENT_COUNT_HEADER = "月租车辆数(辆,参考)"
UTILIZATION_HEADER = "泊位利用率"
SATURATION_HEADER = "是否出现过饱和情况"
ACTUAL_HEADER = "实际月收入(元)"
BUDGET_HEADER = "预算月收入(元)"
COMPLETION_HEADER = "月收入完成率"
SPACES_HEADER = "规划车位数"
UNFILLED_HEADERS = (AVERAGE_HEADER, RENT_COUNT_HEADER, UTILIZATION_HEADER, SATURATION_HEADER,
                    ACTUAL_HEADER, BUDGET_HEADER, SPACES_HEADER)
RENT_HEADERS = (NAME_HEADER, "人数(人)", "金额(元)")
CENT = Decimal("0.01")
TITLE_FONT = Font(name="微软雅黑", color="18364B", bold=True, size=16)
HEADER_FONT = Font(name="微软雅黑", color="FFFFFF", bold=True)
HEADER_FILL = PatternFill("solid", fgColor="18364B")
WARNING_FILL = PatternFill("solid", fgColor="FBE8CD")
GOOD_FILL = PatternFill("solid", fgColor="DAF0E4")
OK_CHANNELS = {"已核对并汇总", "查询为零"}
TOTAL_RE = re.compile(r"(?:合计|总计|小计|总数)(?:[：:]?.*)?$")
DURATION_RE = re.compile(r"(?:(\d+)天)?(?:(\d+)小时)?(?:(\d+)分钟)?")
CXYUN_DURATION_RE = re.compile(r"(?:(\d+)[天日])?(?:(\d+)(?:小时|时))?(?:(\d+)(?:分钟|分))?")
AUDIT_COLUMNS = (
    "名单车场", "查找方式", "实际搜索词", "平台项目名称", "项目编码", "查询入场通道",
    "车场查找结果", "通道处理结果", "平台查询条数", "报表条数", "核验条数", "原始报表", "备注",
)
DETAIL_COLUMNS = (
    "名单车场", "平台项目编码", "查询入场通道", "来源报表", "所属车场", "状态",
    "车牌号", "入场通道", "入场时间", "出场通道", "出场时间", "停车时长", "订单号",
)
XLS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
UNKNOWN = object()
COORD = r"\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}"


@dataclass(frozen=True)
class LedgerSite:
    row: int
    name: str
    project_code: str = ""


@dataclass(frozen=True)
class LedgerSpec:
    sheet_name: str
    header_row: int
    name_column: int
    duration_column: int
    sites: tuple[LedgerSite, ...]
    total_rows: tuple[int, ...]

    @property
    def names(self):
        return [site.name for site in self.sites]


@dataclass(frozen=True)
class OrderRecord:
    sheet: str
    row: int
    source: str
    code: str
    state: str
    plate: str
    entry_gate: str
    exit_gate: str
    entered: datetime | None
    exited: datetime | None
    minutes: int | None
    counted: bool

    @property
    def anchor(self):
        return f"{self.sheet}!{self.row}"


@dataclass
class ReportReview:
    audit_rows: list
    counts: Counter
    by_site: dict
    issues: list
    duplicate_rows: list
    cxyun_receipts: list


def _text(value):
    return str(value).strip() if value is not None else ""


def _header(value):
    return re.sub(r"\s+", "", normalize("NFKC", _text(value)))


def _locate_sheet(workbook):
    candidates = []
    for sheet in workbook.worksheets:
        if sheet.title in REVIEW_SHEETS or sheet.sheet_state != "visible":
            continue
        for row, values in enumerate(sheet.iter_rows(min_row=1, max_row=min(sheet.max_row or 100, 100), values_only=True), 1):
            headers = [_header(value) for value in values]
            if NAME_HEADER in headers and HOURS_HEADER in headers:
                if headers.count(NAME_HEADER) != 1 or headers.count(HOURS_HEADER) != 1:
                    raise ValueError(f"工作表“{sheet.title}”包含重复的地块名称或月总停车时长表头。")
                candidates.append((sheet, row, headers.index(NAME_HEADER)+1, headers.index(HOURS_HEADER)+1))
                break
    if len(candidates) != 1:
        raise ValueError("台账须包含唯一一张同时具有“地块名称”和“月总停车时长（小时）”表头的可见工作表。")
    return candidates[0]


def _spec(workbook):
    sheet, header_row, name_column, duration_column = _locate_sheet(workbook)
    header = next(sheet.iter_rows(min_row=header_row, max_row=header_row, values_only=True))
    code_columns = [index for index, value in enumerate(header) if _header(value) in {"项目编号", "项目编码"}]
    last_column = max([name_column, *(index + 1 for index in code_columns)])
    sites = []
    totals = []
    names = set()
    for row, values in enumerate(sheet.iter_rows(min_row=header_row+1, max_col=last_column, values_only=True), header_row+1):
        if any(TOTAL_RE.fullmatch(_text(value)) for value in values[:name_column]):
            totals.append(row)
            continue
        value = values[name_column - 1]
        name = _text(value)
        if not name or name == NAME_HEADER or name.startswith(("说明：", "备注：", "口径说明：")):
            continue
        if not isinstance(value, str) or name.startswith(("=", "#")):
            raise ValueError(f"台账第 {row} 行地块名称须为文字。")
        canonical = normalize("NFKC", name)
        if canonical in names:
            raise ValueError(f"台账第 {row} 行地块名称重复，请合并或改用唯一名称。")
        names.add(canonical)
        codes = {_header(int(value) if isinstance(value, float) and value.is_integer() else value)
                 for index in code_columns if (value := values[index]) is not None}
        codes.difference_update({"", "-", "无", "待补"})
        if len(codes) > 1:
            raise ValueError(f"台账第 {row} 行的项目编号与项目编码不一致。")
        sites.append(LedgerSite(row, name, next(iter(codes), "")))
    if not sites:
        raise ValueError("台账地块名称列中没有停车场。")
    return LedgerSpec(sheet.title, header_row, name_column, duration_column, tuple(sites), tuple(totals))


def _unfilled_columns(values):
    headers = [_header(value) for value in values]
    fields = UNFILLED_HEADERS + ((COMPLETION_HEADER,) if COMPLETION_HEADER in headers else ())
    issues = [field for field in fields if headers.count(field) != 1]
    if issues:
        raise ValueError("已运营停车场台账2缺少唯一表头：" + "、".join(issues))
    return {field: headers.index(field) + 1 for field in fields}


def read_ledger(path, *, unfilled=False):
    """Find the authoritative roster in a single Excel input sheet."""
    path = Path(path)
    if path.suffix.lower() != ".xlsx" or not path.is_file():
        raise ValueError("请选择有效的 .xlsx 台账文件。")
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        spec = _spec(workbook)
        if unfilled:
            values = next(workbook[spec.sheet_name].iter_rows(min_row=spec.header_row, max_row=spec.header_row,
                                                             values_only=True))
            _unfilled_columns(values)
        return spec
    finally:
        workbook.close()


def decimal_value(value, *, currency=False):
    if not isinstance(value, (int, float, Decimal, str)) or isinstance(value, bool):
        return None
    raw = normalize("NFKC", str(value)).strip()
    if currency:
        raw = raw.removeprefix("¥").strip()
    if not re.fullmatch(r"[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?", raw):
        return None
    try:
        return Decimal(raw.replace(",", ""))
    except InvalidOperation:
        return None


def read_rent(path, names):
    """Match one monthly rent row to one ledger site, using the same name rules as project lookup."""
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        candidates = []
        for sheet in workbook.worksheets:
            if sheet.sheet_state != "visible":
                continue
            for row, values in enumerate(sheet.iter_rows(max_row=min(sheet.max_row or 100, 100), values_only=True), 1):
                headers = [_header(value) for value in values]
                if all(header in headers for header in RENT_HEADERS):
                    if any(headers.count(field) != 1 for field in RENT_HEADERS):
                        raise ValueError("月租明细存在重复的地块、人数或金额表头。")
                    candidates.append((sheet, row, tuple(headers.index(field) for field in RENT_HEADERS)))
                    break
        if len(candidates) != 1:
            raise ValueError("月租明细须包含唯一一张有地块名称、人数（人）和金额（元）的可见工作表。")
        sheet, header_row, (name_column, count_column, amount_column) = candidates[0]
        rows = {}
        for row, values in enumerate(sheet.iter_rows(min_row=header_row + 1, values_only=True), header_row + 1):
            name = _text(values[name_column])
            if not name or TOTAL_RE.fullmatch(name) or name.startswith(("说明：", "备注：")):
                continue
            people = decimal_value(values[count_column])
            amount = decimal_value(values[amount_column], currency=True)
            rows[str(row)] = (name, int(people) if people is not None and people >= 0
                              and people == people.to_integral_value() else None,
                              amount if amount is not None and amount >= 0 else None)
        if not rows:
            raise ValueError("月租明细的地块名称列没有数据。")
        matches = match_catalog(names, [(record[0], row) for row, record in rows.items()])
        result = {}
        for match in matches:
            name = match["source_name"]
            row = match["project_code"]
            if match["state"] != "matched":
                note = "月租明细有多个对应候选，需核对地块名称。" if match["state"] == "ambiguous" else "月租明细没有该地块。"
                result[name] = (None, None, note)
                continue
            _, people, amount = rows[row]
            fields = [label for label, value in (("人数", people), ("金额", amount)) if value is None]
            note = f"月租明细第 {row} 行的{'、'.join(fields)}为空或格式无效。" if fields else ""
            result[name] = (people, amount, note)
        return result
    finally:
        workbook.close()


def _timestamp(value):
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    try:
        return datetime.fromisoformat(_text(value)).replace(tzinfo=None)
    except ValueError:
        return None


def _minutes(value, *, cxyun=False):
    if isinstance(value, timedelta):
        whole, extra = divmod(value.total_seconds(), 60)
        return int(whole) if whole >= 0 and not extra else None
    if isinstance(value, time) and value.second == value.microsecond == 0:
        return value.hour * 60 + value.minute
    text = re.sub(r"\s+", "", _text(value))
    pattern = CXYUN_DURATION_RE if cxyun else DURATION_RE
    match = pattern.fullmatch(text) if text else None
    if match is None:
        return None
    days, hours, minutes = (int(component or 0) for component in match.groups())
    return days * 1440 + hours * 60 + minutes


def _integer(value):
    return int(value) if isinstance(value, (int, float)) and not isinstance(value, bool) and isfinite(value) and value >= 0 and int(value) == value else None


def _positions(values, required, sheet):
    headers = [_text(value) for value in values]
    for title in required:
        if headers.count(title) != 1:
            raise ValueError(f"报表“{sheet}”缺少唯一的“{title}”字段。")
    return [headers.index(title) for title in required]


def _items(row, positions):
    return [row[i] if i < len(row) else None for i in positions]


def _audit(input_book, start, end):
    try:
        sheet = input_book["车场与通道核对"]
    except KeyError:
        raise ValueError("报表缺少“车场与通道核对”工作表。") from None
    sheet.reset_dimensions()
    rows = iter(sheet.values)
    next(rows, None)
    period = next(rows, ())
    dates = re.findall(r"\d{4}-\d{2}-\d{2}", _text(period[0]) if period else "")
    if dates != [start.isoformat(), end.isoformat()]:
        raise ValueError("所选日期范围与已核验报表中的日期不一致。")
    next(rows, None)
    next(rows, None)
    positions = _positions(next(rows, ()), AUDIT_COLUMNS, sheet.title)
    audit_rows = []
    expected = {}
    verified_channels = set()
    names_to_code = {}
    code_to_name = {}
    for row in rows:
        site, method, query, park, code, lane, park_state, state, queried, reported, verified, report, note = _items(row, positions)
        site, park, code, lane, report, state = map(_text, (site, park, code, lane, report, state))
        if not site:
            continue
        for actual, index, key in ((code, names_to_code, site), (site, code_to_name, code)):
            if code and actual != index.setdefault(key, actual):
                raise ValueError("车场与通道报表包含冲突的名单车场和项目编码。")
        queried, reported, verified = map(_integer, (queried, reported, verified))
        if state in OK_CHANNELS:
            if not code or not park or not lane or queried is None or verified != queried or (reported is not None and reported != verified):
                raise ValueError(f"{site}的入场通道审计条数或项目标识不一致。")
            if state == "查询为零" and verified:
                raise ValueError(f"{site}的零记录通道含有报表明细。")
            key = (site, code, lane, report)
            if key[:3] in verified_channels:
                raise ValueError(f"{site}存在重复的通道报表。")
            verified_channels.add(key[:3])
            expected[key] = (park, verified)
        audit_rows.append((site, method, query, park, code, lane, park_state, state, queried, reported, verified, report, note))
    return audit_rows, expected


def _analyze_report(path, start, end):
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        audit, expected = _audit(workbook, start, end)
        counts = Counter()
        by_site = defaultdict(Counter)
        actual_counts = Counter()
        studies = {}
        duplicates = defaultdict(list)
        issues = []
        for sheet in workbook.worksheets:
            if not sheet.title.startswith("车辆明细"):
                continue
            sheet.reset_dimensions()
            rows = iter(sheet.values)
            indices = _positions(next(rows, ()), DETAIL_COLUMNS, sheet.title)
            for line, row in enumerate(rows, 2):
                source, code, requested, filename, park, state, plate, entry_gate, entered, exit_gate, exited, duration, order = _items(row, indices)
                source, code, requested, filename, park, state, plate, entry_gate, exit_gate, order = map(_text, (
                    source, code, requested, filename, park, state, plate, entry_gate, exit_gate, order,
                ))
                if not source and not any(row):
                    continue
                key = (source, code, requested, filename)
                if key not in expected or expected[key][0] != park or entry_gate != requested:
                    raise ValueError(f"{sheet.title}第 {line} 行与已核验的车场、查询通道或来源报表不符。")
                entered, exited = _timestamp(entered), _timestamp(exited)
                cxyun = code.startswith("CXYUN-")
                event = entered if cxyun else {"入场": entered, "出场": exited}.get(state)
                if state not in {"入场", "出场"} or event is None or not start <= event.date() <= end:
                    raise ValueError(f"{sheet.title}第 {line} 行的事件状态或发生日期超出核验范围。")
                actual_counts[key] += 1
                counts["records"] += 1
                stats = by_site[source]
                stats["records"] += 1
                reason = []
                minutes = _minutes(duration, cxyun=cxyun)
                counted = minutes is not None and (cxyun or state == "出场")
                if state == "入场":
                    counts["entry_records"] += 1
                    if exited is not None or (_text(duration) and not cxyun):
                        reason.append("入场状态附出场时间或停车时长")
                else:
                    counts["exit_records"] += 1
                    if not counted:
                        counts["excluded_exits"] += 1
                        reason.append("停车时长无法识别" if _text(duration) else "缺少停车时长")
                    if entered is None:
                        reason.append("缺少有效入场时间")
                    elif exited is None:
                        reason.append("缺少有效出场时间")
                    elif entered > exited:
                        reason.append("入场晚于出场")
                    elif counted and not 0 <= minutes * 60 - (exited - entered).total_seconds() < 60:
                        reason.append("报表时长与进出场时间差非整分钟口径")
                if counted:
                    stats["minutes"] += minutes
                    stats["included"] += 1
                elif cxyun and state == "入场" and _text(duration):
                    reason.append("智慧停车停车时长无法识别")
                if reason:
                    issues.append((source, code, f"{sheet.title}!{line}", state, "、".join(reason), "已按报表计入" if counted else "未计入"))
                if order:
                    detail = OrderRecord(sheet.title, line, source, code, state, plate, entry_gate,
                                         exit_gate, entered, exited, minutes, counted)
                    if order in studies:
                        duplicates[order].append(detail)
                    else:
                        studies[order] = detail
        if any(actual_counts[key] != value[1] for key, value in expected.items()):
            raise ValueError("报表明细实际条数与通道核验条数不一致。")
        duplicate_rows = [_duplicate_group([studies[order], *records]) for order, records in duplicates.items()]
        receipts = []
        if "智慧停车分段核对" in workbook:
            sheet = workbook["智慧停车分段核对"]
            sheet.reset_dimensions()
            receipts = list(sheet.iter_rows(min_row=2, values_only=True))
        return ReportReview(audit, counts, by_site, issues, duplicate_rows, receipts)
    finally:
        workbook.close()


def _duplicate_group(rows):
    first = rows[0]
    compatible = first.plate and first.entered and first.entry_gate and first.exit_gate and all(
        row.counted and row.exited is not None and row.entered is not None and row.exited >= row.entered
        and (row.code, row.plate, row.entered, row.entry_gate, row.exit_gate)
        == (first.code, first.plate, first.entered, first.entry_gate, first.exit_gate) for row in rows
    )
    if compatible:
        latest = max(rows, key=lambda row: row.exited)
        removed = [row for row in rows if row is not latest]
        return (first.source, first.code, "同车牌、同入场时间和通道", latest.anchor,
                "、".join(row.anchor for row in removed), sum(row.minutes for row in removed))
    reason = "车牌不同，保留待核对" if len({row.plate for row in rows if row.plate}) > 1 else "记录身份或状态待人工核对"
    return (first.source, first.code, reason, "、".join(row.anchor for row in rows), "", 0)


def _style_sheet(sheet, title, widths):
    sheet.sheet_view.showGridLines = False
    for index, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.append([title])
    sheet["A1"].font = TITLE_FONT
    sheet.row_dimensions[1].height = 28


def _append(sheet, values):
    sheet.append(values)
    for cell in sheet[sheet.max_row][:len(values)]:
        if isinstance(cell.value, str):
            cell.data_type = "s"


def _header_row(sheet, values):
    _append(sheet, values)
    sheet.row_dimensions[sheet.max_row].height = 24
    for cell in sheet[sheet.max_row][:len(values)]:
        cell.font, cell.fill = HEADER_FONT, HEADER_FILL
        cell.alignment = Alignment(vertical="center", wrap_text=True)


def _section(sheet, title, headers, records):
    if records:
        sheet.append([])
        _append(sheet, [title])
        sheet.cell(sheet.max_row, 1).font = TITLE_FONT
        _header_row(sheet, headers)
        for fields in records:
            _append(sheet, fields)
            for cell in sheet[sheet.max_row][:len(fields)]:
                cell.alignment = Alignment(vertical="center", wrap_text=True)


def _ledger_issues(spec, original_values, source_sheet):
    sheet = original_values[spec.sheet_name]
    headers = [_header(cell.value) for cell in source_sheet[spec.header_row]]
    cost = next((i for i, value in enumerate(headers, 1) if value.startswith("建设费")), None)
    returns = next((i for i, value in enumerate(headers, 1) if value.startswith("投资回收期")), None)
    if cost is None or returns is None:
        return []
    issues = []
    for site in spec.sites:
        value = sheet.cell(site.row, returns)
        if value.data_type == "e":
            source_cost = sheet.cell(site.row, cost)
            formula = source_sheet.cell(site.row, returns).value
            cost_pattern = rf"\$?{get_column_letter(cost)}\$?{site.row}\s*\*"
            if value.value == "#VALUE!" and isinstance(source_cost.value, str) and isinstance(formula, str) and re.search(cost_pattern, formula, re.I):
                note = "建设费为非空文本，公式执行乘除运算时报错"
            else:
                note = "检查台账原有公式和引用值"
            issues.append((site.name, value.coordinate, value.value, source_cost.coordinate, source_cost.value, note))
    return issues


def _render_reviews(workbook, spec, review, start, end, amounts, missing, existing_errors):
    for title in REVIEW_SHEETS:
        if title in workbook.sheetnames:
            del workbook[title]
    audit = workbook.create_sheet(REVIEW_SHEETS[0])
    _style_sheet(audit, "车场与入场通道核对", (33, 15, 30, 35, 15, 23, 18, 21, 15, 15, 15, 55, 60))
    _append(audit, (f"查询区间 {start.isoformat()} 至 {end.isoformat()}，含首尾两天",))
    _header_row(audit, AUDIT_COLUMNS)
    for values in review.audit_rows:
        _append(audit, values)
        audit.cell(audit.max_row, 8).fill = GOOD_FILL if values[7] in OK_CHANNELS else WARNING_FILL
        for column in (3, 13):
            audit.cell(audit.max_row, column).alignment = Alignment(vertical="center", wrap_text=True)
    audit.freeze_panes = "C4"
    audit.auto_filter.ref = f"A3:M{audit.max_row}"

    summary = workbook.create_sheet(REVIEW_SHEETS[1])
    _style_sheet(summary, "停车时长导出汇总", (35, 18, 27, 31, 31, 38))
    _append(summary, (f"查询区间 {start.isoformat()} 至 {end.isoformat()}，含首尾两天。出入状态未选。",))
    _header_row(summary, ("核对项目", "本次结果"))
    total = sum(amounts.values())
    proposed = sum(row[-1] for row in review.duplicate_rows if row[0] in amounts)
    verified_channels = sum(row[7] in OK_CHANNELS for row in review.audit_rows)
    matched = len({row[0] for row in review.audit_rows if row[6] == "已匹配"})
    keyword = len({row[0] for row in review.audit_rows if _text(row[1]) in {"关键词", "关键字"}})
    summary_values = (
        ("台账地块数", len(spec.sites)), ("已更新地块数", len(amounts)), ("未覆盖或待核对地块数", len(missing)),
        ("已匹配地块数", matched), ("关键词匹配地块数", keyword), ("通过核验的入场通道数", verified_channels),
        ("报表核验行数", review.counts["records"]), ("入场记录数", review.counts["entry_records"]),
        ("出场记录数", review.counts["exit_records"]), ("缺少或无法解析时长的出场数", review.counts["excluded_exits"]),
        ("本次写入月总停车时长（小时）", total / 60), ("重复订单核对组数", len(review.duplicate_rows)),
        ("同一次停放拟扣减（分钟）", proposed), ("拟扣减后时长（小时）", (total-proposed)/60),
    )
    for label, value in summary_values:
        _append(summary, (label, value))
        summary.cell(summary.max_row, 2).number_format = HOURS_FORMAT if label.endswith("（小时）") else COUNT_FORMAT
    _append(summary, ("利民按可解析的出场时长累计。智慧停车按入场时间筛选并累计页面提供的可解析停车时长。",))
    _append(summary, ("重复订单扣减为复核建议，写入台账的时长保留原报表口径。",))
    if missing:
        _append(summary, ("本次写入时长仅包含已更新地块。原台账合计可能包含待核对地块已有的数值。",))
    _section(summary, "待核对地块", ("地块名称", "台账行号", "问题"), missing)
    _section(summary, "异常明细", ("名单车场", "项目编码", "来源行位置", "出入状态", "问题", "计入情况"), review.issues)
    _section(summary, "重复订单核对", ("名单车场", "项目编码", "判断依据", "复核或拟保留位置", "拟扣减位置", "拟扣减分钟"), review.duplicate_rows)
    _section(summary, "原台账公式问题", ("地块名称", "公式单元格", "显示结果", "建设费位置", "建设费原值", "待核对原因"), existing_errors)
    if review.cxyun_receipts:
        for column, width in {"G": 13, "H": 18, "I": 63}.items():
            summary.column_dimensions[column].width = width
        first = summary.max_row + 3
        _section(summary, "智慧停车分段核对", ("地块名称", "数据来源", "入场通道", "开始日期", "结束日期",
                "核验条数", "明细页数", "实收金额（元）", "结果或原因"), review.cxyun_receipts)
        for line in range(first, summary.max_row + 1):
            summary.cell(line, 8).number_format = HOURS_FORMAT
    summary.freeze_panes = "A4"
    return {"hours": total / 60, "updated_parks": len(amounts), "unresolved_parks": len(missing),
            "records": review.counts["records"], "entry_records": review.counts["entry_records"],
            "exit_records": review.counts["exit_records"], "excluded_exits": review.counts["excluded_exits"],
            "duplicate_groups": len(review.duplicate_rows), "proposed_minutes": proposed,
            "proposed_hours": (total-proposed)/60, "issue_records": len(review.issues),
            "matched": matched, "keyword": keyword, "verified_channels": verified_channels}


def _formula_references(value, sheet_name, sheet_names):
    if not isinstance(value, str) or re.search(r"\b(?:INDIRECT|OFFSET)\(", value, re.I):
        return None
    try:
        tokens = Tokenizer(value).items
        ranges = []
        for token in tokens:
            if token.type != "OPERAND" or token.subtype != "RANGE":
                continue
            if "!" in token.value:
                name, address = token.value.rsplit("!", 1)
                name = name.strip("'").replace("''", "'")
                sheet = sheet_names.get(name.casefold())
            else:
                sheet, address = sheet_name, token.value
            if sheet is None or (":" not in address and not re.fullmatch(COORD, address, re.I)):
                return None
            ranges.append((sheet, range_boundaries(address)))
        return ranges
    except (TokenizerError, ValueError):
        return None


def _affected_formulas(formulas, changed, sheet_names):
    reverse = defaultdict(set)
    points = defaultdict(list)
    for name, row, column in set(formulas) | changed:
        points[name].append((row, column))
    for cells in points.values():
        cells.sort()
    affected = set(changed)
    for key, formula in formulas.items():
        references = _formula_references(formula.value, key[0], sheet_names)
        if references is None:
            affected.add(key)
            continue
        for name, (left, top, right, bottom) in references:
            if name in REVIEW_SHEETS:
                affected.add(key)
                continue
            positions = points[name]
            start = bisect_left(positions, (top or 1, 1))
            end = bisect_right(positions, (bottom or 1_048_576, 16_384))
            for index in range(start, end):
                row, col = positions[index]
                if (left or 1) <= col <= (right or 16_384):
                    reverse[(name, row, col)].add(key)
    pending = list(affected)
    while pending:
        new = reverse[pending.pop()] - affected
        affected.update(new)
        pending.extend(new)
    return affected


def _number(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool) and isfinite(value)


def _calculate_ledger_formula(formula, value_at):
    if not isinstance(formula, str):
        return UNKNOWN
    formula = re.sub(r"\s+|\$", "", formula).upper()
    match = re.fullmatch(r"=SUM\(([A-Z]+[0-9]+:[A-Z]+[0-9]+)\)", formula)
    if match:
        left, top, right, bottom = range_boundaries(match[1])
        if (right-left+1) * (bottom-top+1) > 50_000:
            return UNKNOWN
        values = [value_at(row, col) for row in range(top, bottom+1) for col in range(left, right+1)]
        if any(v is UNKNOWN or (isinstance(v, str) and v.startswith("#")) for v in values):
            return UNKNOWN
        return sum(value for value in values if _number(value))
    match = re.fullmatch(
        r'=IFERROR\(([A-Z]+[0-9]+)/(?:([A-Z]+[0-9]+)|\(([A-Z]+[0-9]+)\*([0-9]+(?:\.[0-9]+)?)\)),""\)',
        formula,
    )
    if match:
        values = [value_at(row, col) for col, row, _, _ in
                  (range_boundaries(reference) for reference in (match[1], match[2] or match[3]))]
        if any(value is UNKNOWN for value in values):
            return UNKNOWN
        dividend, divisor = (0 if value is None else value for value in values)
        factor = float(match[4] or 1)
        if _number(dividend) and _number(divisor) and divisor and factor:
            return dividend / (divisor * factor)
        return ""
    return UNKNOWN


def _sheet_paths(book):
    xml = etree.fromstring(book.read("xl/workbook.xml"))
    relations = etree.fromstring(book.read("xl/_rels/workbook.xml.rels"))
    targets = {node.get("Id"): node.get("Target") for node in relations}
    return {node.get("name"): normpath(target.lstrip("/") if target.startswith("/") else join("xl", target))
            for node in xml.find(XLS+"sheets") if (target := targets.get(node.get(REL+"id")))}


def _restore_caches(saved, ready, workbook, old_values, changed):
    formulas = {(sheet.title, cell.row, cell.column): cell
                for sheet in workbook.worksheets if sheet.title not in REVIEW_SHEETS
                for row in sheet.iter_rows() for cell in row if cell.data_type == "f"}
    affected = _affected_formulas(formulas, changed, {name.casefold(): name for name in workbook.sheetnames})
    calculated = {}
    cache_values = defaultdict(dict)
    for (name, row, col), formula in formulas.items():
        if (name, row, col) not in affected:
            old = old_values[name].cell(row, col)
            calculated[(name,row,col)] = old.value
            if old.value is not None:
                cache_values[name][formula.coordinate] = (old.data_type, old.value)

    def value_at(name, row, col):
        key = (name, row, col)
        if key in calculated:
            return calculated[key]
        if key in formulas:
            return UNKNOWN
        return workbook[name].cell(row, col).value

    pending = [(key, formula) for key, formula in formulas.items() if key in affected]
    # A rate can appear to the left of the two subtotal formulas it references.
    for _ in range(2):
        unresolved = []
        for (name, row, col), formula in pending:
            value = _calculate_ledger_formula(formula.value, lambda r,c: value_at(name,r,c))
            if value is UNKNOWN:
                unresolved.append(((name, row, col), formula))
                continue
            calculated[(name, row, col)] = value
            cache_values[name][formula.coordinate] = ("n" if _number(value) else "str", value)
        pending = unresolved

    with ZipFile(saved) as authored, ZipFile(ready, "w") as final:
        lookup = _sheet_paths(authored)
        caches = {lookup[name]: cells for name,cells in cache_values.items()}
        for member in authored.infolist():
            data = authored.read(member)
            if member.filename in caches:
                sheet = etree.fromstring(data)
                available = caches[member.filename]
                for cell in sheet.iter(XLS+"c"):
                    item = available.get(cell.get("r"))
                    if item is None or cell.find(XLS+"f") is None:
                        continue
                    kind, value = item
                    kind = {"s":"str", "d":"n"}.get(kind, kind)
                    if isinstance(value,(date,time,timedelta)):
                        value = to_excel(value, workbook.epoch)
                    if isinstance(value,bool):
                        value = int(value)
                    node = cell.find(XLS+"v")
                    if node is None:
                        node = etree.SubElement(cell, XLS+"v")
                    node.text = str(value)
                    cell.set("t", kind)
                data = etree.tostring(sheet, encoding="UTF-8")
            final.writestr(member, data)


def _budget_income(actual):
    budget = actual * Decimal("0.8")
    for threshold, precision in ((10000, "1E3"), (1000, "1E2"), (100, "1E1")):
        if abs(budget) >= threshold:
            return budget.quantize(Decimal(precision), rounding=ROUND_DOWN)
    return budget.quantize(CENT, rounding=ROUND_HALF_UP)


def _write_unfilled(sheet, spec, original_sheet, platform_counts, cxyun_minutes, days, rents, bills, put, targets):
    columns = _unfilled_columns(cell.value for cell in sheet[spec.header_row])
    if COMPLETION_HEADER not in columns:
        column = sheet.max_column + 1
        sheet.cell(spec.header_row, column, COMPLETION_HEADER)
        sheet.column_dimensions[get_column_letter(column)].width = 16
        columns[COMPLETION_HEADER] = column
    issues, income = [], []

    def write_completion(row):
        actual = sheet.cell(row, columns[ACTUAL_HEADER])
        budget = sheet.cell(row, columns[BUDGET_HEADER])
        rate = sheet.cell(row, columns[COMPLETION_HEADER])
        put(rate, f'=IFERROR({actual.coordinate}/{budget.coordinate},"")', "0.00%", recalculate=True)

    for site in spec.sites:
        name, row = site.name, site.row

        def problem(state, fields, detail):
            issues.append({"name": name, "row": row, "state": state, "fields": fields, "reason": detail})

        def fill(field, value, format_code=None, *, recalculate=False):
            cell = sheet.cell(row, columns[field])
            if cell.data_type == "f":
                problem("ledger_field", field, f"{cell.coordinate} 已有公式，保留待核对。")
                return False
            put(cell, value, format_code, recalculate=recalculate)
            return True

        utilization = sheet.cell(row, columns[UTILIZATION_HEADER])
        if utilization.data_type == "f":
            targets[utilization.coordinate] = (utilization.value, utilization.number_format)
        else:
            problem("ledger_field", UTILIZATION_HEADER, f"{utilization.coordinate} 没有现有公式可沿用。")

        if name in platform_counts or name in cxyun_minutes:
            numerator, divisor = (cxyun_minutes[name], 60 * days) if name in cxyun_minutes else (platform_counts[name], days)
            if fill(AVERAGE_HEADER, numerator / divisor, HOURS_FORMAT):
                spaces = decimal_value(original_sheet.cell(row, columns[SPACES_HEADER]).value)
                if spaces is None or spaces < 0 or spaces != spaces.to_integral_value():
                    problem("ledger_field", SATURATION_HEADER, "规划车位数缺失或无效。")
                else:
                    fill(SATURATION_HEADER, "是" if numerator > spaces * divisor else "否")

        people, rent_income, rent_note = rents[name]
        if rent_note:
            affected = []
            if people is None:
                affected.append(RENT_COUNT_HEADER)
            if rent_income is None:
                affected.extend((ACTUAL_HEADER, BUDGET_HEADER, COMPLETION_HEADER))
            problem("rent_issue", "、".join(affected), rent_note)
        if people is not None:
            fill(RENT_COUNT_HEADER, people, COUNT_FORMAT)

        bill = bills.get(name, {})
        temp_income = decimal_value(bill.get("amount"), currency=True) if bill.get("state") == "verified" else None
        if temp_income is None:
            problem("billing_failed", f"{ACTUAL_HEADER}、{BUDGET_HEADER}、{COMPLETION_HEADER}",
                    bill.get("note") or "没有已核验的临停账单金额。")
        if temp_income is not None and rent_income is not None:
            actual = (temp_income + rent_income).quantize(CENT, rounding=ROUND_HALF_UP)
            budget = _budget_income(actual)
            budget_format = COUNT_FORMAT if budget == budget.to_integral_value() else HOURS_FORMAT
            if fill(ACTUAL_HEADER, float(actual), HOURS_FORMAT, recalculate=True):
                if fill(BUDGET_HEADER, float(budget), budget_format, recalculate=True):
                    write_completion(row)
                income.append((temp_income, rent_income, actual))
    for row in spec.total_rows:
        if all(sheet.cell(row, columns[field]).value is not None for field in (ACTUAL_HEADER, BUDGET_HEADER)):
            write_completion(row)
    return issues, income


def _render_unfilled_review(sheet, issues, income, platform_counts, cxyun_minutes, days):
    _section(sheet, "日均停车量核对", ("核对项目", "本次结果"), [
        ("统计天数", days),
        ("利民纳入日均核对的地块数", len(platform_counts)),
        ("利民纳入日均核对的平台查询总条数", sum(platform_counts.values())),
        ("智慧停车纳入日均核对的地块数", len(cxyun_minutes)),
    ])
    _append(sheet, ("利民日均为已核验的平台查询总条数除以含首尾的统计天数，入场和出场均计入。",))
    if cxyun_minutes:
        _append(sheet, ("智慧停车日均为核验后的停车时长（小时）除以含首尾的统计天数。临停金额来自收费日报的实收金额。",))
    _append(sheet, ("过饱和沿用台账规则，按未舍入的日均停车量与规划车位数比较。",))
    _section(sheet, "收入核对", ("核对项目", "本次结果"), [
        ("已写入实收的地块数", len(income)),
        ("已写入地块的临停金额（元）", float(sum(row[0] for row in income))),
        ("已写入地块的月租金额（元）", float(sum(row[1] for row in income))),
        ("已写入实际月收入（元）", float(sum(row[2] for row in income))),
    ])
    for row in range(sheet.max_row - 2, sheet.max_row + 1):
        sheet.cell(row, 2).number_format = HOURS_FORMAT
    _append(sheet, ("实收需要两项金额均已核对。缺项地块的收入保留原值。",))
    _append(sheet, ("预算按实收的 80% 计算，百元去尾至十元、千元去尾至百元、万元及以上去尾至千元，百元以下保留原值。",))
    _append(sheet, ("月收入完成率为实际月收入除以去尾后的预算月收入，预算为零时留空。",))
    _section(sheet, "已运营停车场台账2字段异常", ("地块名称", "台账行号", "影响字段", "待核对原因"),
             [(item["name"], item["row"], item["fields"], item["reason"]) for item in issues])


def write_ledger(input_path, channel_report_path, output_path, start, end, *, aliases=None, rents=None, bills=None):
    """Write report hours and diagnostics into a separate, atomically published ledger copy."""
    source, report, output = (Path(path).resolve() for path in (input_path, channel_report_path, output_path))
    if len({source, report, output}) != 3 or output.suffix.lower() != ".xlsx":
        raise ValueError("输出台账须为独立的 .xlsx 文件。")
    start, end = (value if isinstance(value, date) else date.fromisoformat(value) for value in (start, end))
    if start > end:
        raise ValueError("起始日期应早于或等于结束日期。")
    review = _analyze_report(report, start, end)
    workbook = load_workbook(source, data_only=False)
    original_values = load_workbook(source, data_only=True)
    try:
        spec = _spec(original_values)
        sheet = workbook[spec.sheet_name]
        existing_errors = _ledger_issues(spec, original_values, sheet)
        audit_by_site = defaultdict(list)
        for row in review.audit_rows:
            audit_by_site[row[0]].append(row)
        aliases = aliases or {}
        requested = [site.name if site.name in audit_by_site else aliases.get(site.name, site.name) for site in spec.sites]
        if len(requested) != len(set(requested)):
            raise ValueError("台账的多个地块对应同一报表名称，请复核项目映射。")
        if set(audit_by_site) - set(requested):
            raise ValueError("报表含当前台账以外的地块，请核对输入文件。")
        missing, amounts, targets, changed = [], {}, {}, set()
        platform_counts = {}
        cxyun_minutes = {}

        def put(cell, value, format_code=None, *, recalculate=False):
            if cell.value != value or recalculate:
                changed.add((spec.sheet_name, cell.row, cell.column))
            cell.value = value
            if format_code:
                cell.number_format = format_code
            targets[cell.coordinate] = (value, cell.number_format)

        for site, source_name in zip(spec.sites, requested, strict=True):
            channels = audit_by_site[source_name]
            complete = bool(channels) and all(row[7] in OK_CHANNELS for row in channels)
            if rents is not None and complete:
                if channels[0][4].startswith("CXYUN-"):
                    cxyun_minutes[site.name] = review.by_site[source_name]["minutes"]
                else:
                    platform_counts[site.name] = sum(row[8] for row in channels)
            target = sheet.cell(site.row, spec.duration_column)
            target.number_format = HOURS_FORMAT
            if target.data_type == "f":
                missing.append((site.name, site.row, "时长单元格已有公式，保留待核对"))
            elif not complete:
                notes = dict.fromkeys(row[12] for row in channels if row[7] not in OK_CHANNELS and row[12])
                missing.append((site.name, site.row, "。".join(notes) or "录入待核对，通道报表未全部通过核验"))
            else:
                minutes = review.by_site[source_name]["minutes"]
                put(target, minutes / 60, HOURS_FORMAT)
                amounts[source_name] = minutes
        for line in spec.total_rows:
            sheet.cell(line, spec.duration_column).number_format = HOURS_FORMAT
        column_letter = get_column_letter(spec.duration_column)
        subtotal = re.compile(rf"=SUM\(\$?{column_letter}\$?\d+:\$?{column_letter}\$?\d+\)", re.IGNORECASE)
        for line in range(spec.header_row + 1, sheet.max_row + 1):
            duration = sheet.cell(line, spec.duration_column)
            if duration.data_type == "f" and isinstance(duration.value, str) and subtotal.fullmatch(duration.value):
                duration.number_format = HOURS_FORMAT
        result = _render_reviews(workbook, spec, review, start, end, amounts, missing, existing_errors)
        if rents is not None:
            days = (end - start).days + 1
            issues, income = _write_unfilled(sheet, spec, original_values[spec.sheet_name], platform_counts,
                                             cxyun_minutes, days, rents, bills or {}, put, targets)
            _render_unfilled_review(workbook[REVIEW_SHEETS[1]], issues, income, platform_counts, cxyun_minutes, days)
            result["unfilled_issues"] = issues
        workbook.calculation = CalcProperties(calcMode="auto", fullCalcOnLoad=True, forceFullCalc=True)
        output.parent.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(dir=output.parent, prefix="parking-ledger-") as staging:
            saved = Path(staging) / "authored.xlsx"
            ready = Path(staging) / "ledger.xlsx"
            workbook.save(saved)
            _restore_caches(saved, ready, workbook, original_values, changed)
            _verify_written(ready, spec, targets)
            ready.replace(output)
        return result
    finally:
        original_values.close()
        workbook.close()


def _verify_written(path, spec, targets):
    with ZipFile(path) as package:
        if package.testzip() is not None:
            raise ValueError("保存的台账未通过 Excel 文件完整性验证。")
    workbook = load_workbook(path, read_only=True, data_only=False)
    try:
        sheet = workbook[spec.sheet_name]
        if not set(REVIEW_SHEETS).issubset(workbook.sheetnames):
            raise ValueError("保存的台账缺少查找与汇总工作表。")
        for row in sheet.iter_rows(min_row=spec.header_row+1):
            for cell in row:
                coord = getattr(cell, "coordinate", None)
                if coord not in targets:
                    continue
                expected, format_code = targets.pop(coord)
                equal = cell.value == expected or (isinstance(expected, float) and isinstance(cell.value, (int, float))
                                                   and isfinite(cell.value) and abs(cell.value - expected) <= 1e-9)
                if not equal or cell.number_format != format_code:
                    raise ValueError(f"台账写入复核失败 {coord}。")
        if targets:
            raise ValueError("保存的台账缺少预期的写入单元格。")
    finally:
        workbook.close()
