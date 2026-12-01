"""将本次寄售单明确约定的押金结算成人民币。"""
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

CENT = Decimal("0.01")


def number(value, label):
    text = str(value).strip().replace("，", ",").replace(",", "")
    try:
        result = Decimal(text)
    except InvalidOperation:
        raise ValueError(f"{label}应为数字，收到「{value}」") from None
    if not result.is_finite() or result < 0:
        raise ValueError(f"{label}应为非负的有限数字")
    return result


def money(value):
    text = str(value).strip().removeprefix("人民币").strip().lstrip("¥￥").removesuffix("元").strip()
    return number(text, "押金金额或基数")


def basis_amount(basis, items):
    if basis not in ("实发零售货值", "实发结算货值"):
        return money(basis)
    total = Decimal(0)
    for item in items:
        if item["retail"] is None:
            raise ValueError(f"{item['name']} 缺少计算{basis}所用的零售价")
        unit = money(item["retail"])
        if basis == "实发结算货值":
            if item["rate"] is None:
                raise ValueError(f"{item['name']} 缺少已核实的结算折扣，无法计算押金基数")
            unit = (unit * number(item["rate"], "结算折扣")).quantize(CENT, rounding=ROUND_HALF_UP)
        total += unit * item["qty"]
    return total


def deposit_for_order(terms, items):
    """条款属于整张寄售单。不同商品行转述同一条款时只收一次。"""
    amounts = set()
    scopes = set()
    for term in terms:
        fixed = term.get("amount")
        rate = term.get("rate")
        base = term.get("base")
        amount = None if fixed in (None, "") else money(fixed).quantize(CENT, rounding=ROUND_HALF_UP)
        if rate not in (None, ""):
            text = str(rate).strip().replace("％", "%")
            ratio = number(text.removesuffix("%"), "押金比例")
            if text.endswith("%"):
                ratio /= 100
            if ratio > 1:
                raise ValueError(f"押金比例「{rate}」超出范围，请用 30% 或 0.3 这样的写法")
            if ratio and base in (None, ""):
                raise ValueError("已注明押金比例，请补充约定的押金基数，如金额或实发零售货值")
            computed = ((basis_amount(base, items) * ratio) if ratio else Decimal(0)).quantize(
                CENT, rounding=ROUND_HALF_UP)
            if amount is not None and amount != computed:
                raise ValueError(f"约定押金金额 {amount} 元与按比例计算的 {computed} 元不一致")
            amount = computed
        if amount is None:
            raise ValueError("有押金条款，请补充本次固定金额或比例和基数")
        amounts.add(amount)
        note = str(term.get("scope_note") or "").strip()
        if note:
            scopes.add(note)
    if len(amounts) > 1 or len(scopes) > 1:
        raise ValueError("同一张寄售单的押金条款不一致，请核对原单")
    amount = next(iter(amounts), Decimal(0))
    return {"amount": amount, "scope_note": next(iter(scopes), "")} if amount else None
