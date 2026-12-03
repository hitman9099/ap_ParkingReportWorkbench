"""Read the portal's filtered transaction aggregate without paging through orders."""

from datetime import datetime, time
from decimal import Decimal, ROUND_HALF_UP
import re
from urllib.parse import urlsplit

from patchright.sync_api import Error as BrowserError
from patchright.sync_api import TimeoutError as BrowserTimeout
from patchright.sync_api import expect

from ledger import CENT, decimal_value
from parking_channel_batch import selected_text
from parking_export import control, open_menu, open_select, set_dates, site_request


TEMPORARY = re.compile(r"^(?:临时停车|临时车辆|临时车|临停)(?:费|缴费|收费|支付)?$")
ORDER_LIST = "/parkOrder/list"


def _select(page, label):
    combo = control(page, label, ".//*[@role='combobox']", "[role=combobox]:visible")
    combo.wait_for(state="visible", timeout=12_000)
    return combo


def _select_park(page, park):
    combo = _select(page, "停车场")
    if selected_text(combo) != park:
        open_select(combo)
        page.get_by_role("option", name=park, exact=True).filter(visible=True).click(timeout=6_000)
        if selected_text(combo) != park:
            raise ValueError("电子支付账单选择的停车场与平台项目不符。")


def _select_temporary(page):
    expand = page.get_by_role("button", name="展开", exact=True).filter(visible=True)
    charge_type = page.get_by_text("车类", exact=True).filter(visible=True)
    if not charge_type.is_visible() and expand.count() == 1:
        expand.click()
    combo = _select(page, "车类")
    if not TEMPORARY.fullmatch(selected_text(combo)):
        open_select(combo)
        options = page.get_by_role("option", name=TEMPORARY).filter(visible=True)
        try:
            options.first.wait_for(state="visible", timeout=5_000)
        except BrowserTimeout:
            page.keyboard.press("Escape")
            raise ValueError("电子支付账单没有可选的临停车类，请检查车类配置。") from None
        if options.count() != 1:
            page.keyboard.press("Escape")
            raise ValueError("电子支付账单有多个临停车类，需核对筛选范围。")
        options.click()
    selection = selected_text(combo)
    if not TEMPORARY.fullmatch(selection):
        raise ValueError("电子支付账单未确认选中临停车类。")
    return selection


def _nonnegative_count(value):
    count = decimal_value(value)
    if count is None or count < 0 or count != count.to_integral_value():
        raise ValueError("电子支付账单未返回可核对的交易笔数。")
    return int(count)


def _aggregate(body):
    if not isinstance(body, dict) or str(body.get("code")) != "0":
        raise ValueError("电子支付账单查询未成功，请检查平台权限或查询条件。")
    rows = _nonnegative_count(body.get("count"))
    detail = body.get("other")
    if detail is None and rows == 0:
        return 0, 0, Decimal("0.00")
    if not isinstance(detail, dict):
        raise ValueError("电子支付账单未返回交易汇总，无法核对临停金额。")
    raw_count = detail.get("payNum")
    transactions = _nonnegative_count(0 if raw_count is None and rows == 0 else raw_count)
    raw_amount = detail.get("amountSum")
    amount = Decimal("0") if raw_amount is None and not rows and not transactions else decimal_value(raw_amount, currency=True)
    if amount is None or bool(rows) != bool(transactions) or (not transactions and amount != 0):
        raise ValueError("电子支付账单的交易金额缺失或与笔数不一致。")
    return rows, transactions, amount.quantize(CENT, rounding=ROUND_HALF_UP)


def _card(page, label):
    return page.locator(".li-div:visible").filter(
        has=page.locator(".li-div-label").filter(has_text=re.compile("^" + label + "$"))
    ).locator(".li-div-value:visible")


def _check_request(request, start, end):
    try:
        body = request.post_data_json
    except (ValueError, BrowserError):
        body = None
    if (not isinstance(body, dict)
            or body.get("timeStart") != start.isoformat(sep=" ", timespec="seconds")
            or body.get("timeEnd") != end.isoformat(sep=" ", timespec="seconds")
            or body.get("chargeType") in (None, "")
            or body.get("parkId") in (None, "")
            or any(body.get(field) for field in ("plate", "laneId", "sourceType"))):
        raise ValueError("电子支付账单的提交条件与预期的车场、日期和临停车类不符。")


def read_temporary_amount(page, park, first_day, last_day, check_cancelled):
    start = datetime.combine(first_day, time.min)
    end = datetime.combine(last_day, time(23, 59, 59))
    open_menu(page, "报表汇总", "电子支付账单")
    money = _card(page, "交易金额")
    money.wait_for(state="visible", timeout=12_000)
    _select_park(page, park)
    selection = _select_temporary(page)
    set_dates(page, start, end, "时间")
    check_cancelled()
    expect(page.locator(".el-loading-mask:visible")).to_have_count(0, timeout=12_000)
    query = page.get_by_role("button", name="查询", exact=True).filter(visible=True)

    def is_order_list(request):
        return site_request(request) and urlsplit(request.url).path.rstrip("/").endswith(ORDER_LIST)

    submitted = set()

    def track(request):
        if is_order_list(request):
            submitted.add(request)

    page.on("request", track)
    try:
        with page.expect_response(lambda response: response.request in submitted, timeout=15_000) as pending:
            query.click(timeout=12_000)
        response = pending.value
    finally:
        page.remove_listener("request", track)
    if not response.ok:
        raise ValueError("读取电子支付账单失败，请检查平台权限或网络。")
    _check_request(response.request, start, end)
    try:
        body = response.json()
    except (ValueError, TypeError) as error:
        raise ValueError("电子支付账单响应无法解析，请重新验证登录。") from error
    rows, transactions, amount = _aggregate(body)
    expect(page.locator(".el-loading-mask:visible")).to_have_count(0, timeout=12_000)
    card_amount = decimal_value(money.inner_text(), currency=True)
    card_count = _nonnegative_count(_card(page, "交易笔数").inner_text())
    if card_amount != amount or card_count != transactions:
        raise ValueError("平台显示的交易金额或交易笔数与查询汇总不符。")
    return {"state": "verified", "amount": str(amount), "rows": rows, "temporary_rows": transactions,
            "charge_type": selection}
