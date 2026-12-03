"""会员空间平台 · 价格规则核心纯函数（Python 3.11 标准库，零第三方依赖）。

本模块把《价格规则表模板》的四条业务规则固化成可测试的纯函数，
供 tools/check_workbook.py 与 tests/ 复用：

1. 唯一性冲突判定：同一 站点 + 空间产品类型 + 房源等级 + 计价单位，同一时间只能有 1 条「生效」规则。
2. 成交单价公式：目录价 × 付款方式系数 × 长租系数 × (1 - 折扣率)，按分四舍五入。
3. 系数连乘（不是相加）。
4. 业务约束：生效日期不得早于录入日期；年付要求租期不少于 12 个月。

金额一律以「分」为整数口径；目录价以「元」录入，同时维护「目录价（分，整数）」列。
取整统一使用 decimal.ROUND_HALF_UP（0.5 向上），不使用 Python 内置 round（银行家舍入）。
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
from typing import Dict, List, Optional, Sequence, Tuple

PRODUCT_TYPES: Tuple[str, ...] = ("开放工位", "固定工位", "独立办公室", "整层定制", "会议室", "活动场地")
ROOM_GRADES: Tuple[str, ...] = ("A", "B", "C")
BILLING_UNITS: Tuple[str, ...] = ("工位·月", "平方米·月", "小时", "半天", "整天")
RULE_STATUSES: Tuple[str, ...] = ("草稿", "生效", "停用")

CATALOG_HEADERS: Tuple[str, ...] = (
    "规则编号",
    "站点",
    "空间产品类型",
    "房源等级",
    "计价单位",
    "目录价（元）",
    "目录价（分，整数）",
    "最短租期（月）",
    "物业费（元·平方米·月）",
    "押金月数",
    "生效日期",
    "失效日期",
    "状态",
    "备注",
)

PAYMENT_COEFFICIENTS: Dict[str, Decimal] = {
    "月付": Decimal("1.00"),
    "季付": Decimal("0.98"),
    "半年付": Decimal("0.96"),
    "年付": Decimal("0.93"),
}

LONG_TERM_COEFFICIENTS: Dict[int, Decimal] = {
    12: Decimal("0.95"),
    24: Decimal("0.92"),
}

# 付款方式对租期的硬性要求（月）。需求原文：年付要求租期不少于 12 个月。
PAYMENT_MIN_MONTHS: Dict[str, int] = {"年付": 12}

# 失效日期留空表示长期有效，用一个极大日期参与区间比较。
OPEN_ENDED = date(9999, 12, 31)


def to_cents(yuan: object) -> int:
    # 元 -> 分，四舍五入（ROUND_HALF_UP，0.5 向上）。
    # to_cents("1280.00") -> 128000 ; to_cents("0.125") -> 13
    value = Decimal(str(yuan)) * Decimal(100)
    return int(value.quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def long_term_coefficient(lease_months: int) -> Decimal:
    # 长租系数：按满足的最高档取值（不叠加），未达 12 个月按 1.00。
    # 11 -> 1.00 ; 12 -> 0.95 ; 24 -> 0.92
    best = Decimal("1.00")
    for threshold in sorted(LONG_TERM_COEFFICIENTS):
        if lease_months >= threshold:
            best = LONG_TERM_COEFFICIENTS[threshold]
    return best


def payment_coefficient(payment_method: str) -> Decimal:
    # 付款方式系数。未知付款方式直接报错，避免静默按 1.00 计算。
    if payment_method not in PAYMENT_COEFFICIENTS:
        raise KeyError("未知付款方式: " + str(payment_method))
    return PAYMENT_COEFFICIENTS[payment_method]


def transaction_unit_price_cents(
    catalog_yuan: object,
    payment_method: str,
    lease_months: int,
    discount_rate: object = Decimal("0"),
) -> int:
    # 成交单价（分）。
    # 成交单价（元） = 目录价（元） × 付款方式系数 × 长租系数 × (1 - 折扣率)
    # 成交单价（分） = ROUND_HALF_UP(成交单价（元） × 100)
    # 两个系数是连乘关系，不是相加。
    discount = Decimal(str(discount_rate))
    if discount < 0 or discount >= 1:
        raise ValueError("折扣率必须落在 [0, 1) 区间，收到: " + str(discount))
    price = (
        Decimal(str(catalog_yuan))
        * payment_coefficient(payment_method)
        * long_term_coefficient(lease_months)
        * (Decimal(1) - discount)
    )
    return to_cents(price)


@dataclass(frozen=True)
class PriceRule:
    # 一行「目录价」规则的内存表示。

    rule_id: str
    site: str
    product_type: str
    grade: str
    billing_unit: str
    catalog_yuan: Decimal
    catalog_cents: int
    min_months: int
    property_fee_yuan: Decimal
    deposit_months: int
    effective_from: date
    effective_to: Optional[date]
    status: str
    remark: str = ""

    @property
    def dimension_key(self) -> Tuple[str, str, str, str]:
        # 唯一性判定维度：站点 + 空间产品类型 + 房源等级 + 计价单位。
        return (self.site, self.product_type, self.grade, self.billing_unit)

    @property
    def interval(self) -> Tuple[date, date]:
        # 生效区间，左闭右开 [生效日期, 失效日期)；失效日期留空为长期有效。
        return (self.effective_from, self.effective_to or OPEN_ENDED)


def intervals_overlap(a: PriceRule, b: PriceRule) -> bool:
    # 两个生效区间是否相交（左闭右开口径）。
    a0, a1 = a.interval
    b0, b1 = b.interval
    return max(a0, b0) < min(a1, b1)


def conflict_priority_key(rule: PriceRule) -> Tuple[date, str]:
    # 冲突时的优先级：生效日期早者优先；同日则规则编号小者优先。
    return (rule.effective_from, rule.rule_id)


def find_conflicts(rules: Sequence[PriceRule]) -> List[Dict[str, object]]:
    # 找出所有「同一维度同一时间多条生效」的冲突。
    # 只把 状态 == 生效 的行纳入判定；草稿与停用不占用生效区间。
    active = [r for r in rules if r.status == "生效"]
    conflicts: List[Dict[str, object]] = []
    for i in range(len(active)):
        for j in range(i + 1, len(active)):
            a, b = active[i], active[j]
            if a.dimension_key != b.dimension_key:
                continue
            if not intervals_overlap(a, b):
                continue
            overlap = (
                max(a.effective_from, b.effective_from),
                min(a.interval[1], b.interval[1]),
            )
            winner = a if conflict_priority_key(a) <= conflict_priority_key(b) else b
            conflicts.append(
                {
                    "key": a.dimension_key,
                    "rule_ids": (a.rule_id, b.rule_id),
                    "overlap": overlap,
                    "authoritative_rule_id": winner.rule_id,
                }
            )
    return conflicts


def validate_rule(
    rule: PriceRule,
    entry_date: date,
    payment_method: Optional[str] = None,
    lease_months: Optional[int] = None,
) -> List[str]:
    # 校验单条规则，返回错误码列表（空列表表示通过）。
    # entry_date：录入日期（该行写入平台的时间），生效日期不得早于它。
    errors: List[str] = []
    if rule.product_type not in PRODUCT_TYPES:
        errors.append("INVALID_PRODUCT_TYPE")
    if rule.grade not in ROOM_GRADES:
        errors.append("INVALID_GRADE")
    if rule.billing_unit not in BILLING_UNITS:
        errors.append("INVALID_BILLING_UNIT")
    if rule.status not in RULE_STATUSES:
        errors.append("INVALID_STATUS")
    if rule.catalog_yuan <= 0:
        errors.append("NON_POSITIVE_CATALOG_PRICE")
    if rule.catalog_cents != to_cents(rule.catalog_yuan):
        errors.append("CATALOG_CENTS_MISMATCH")
    if rule.min_months < 1:
        errors.append("MIN_MONTHS_BELOW_ONE")
    if rule.deposit_months < 0:
        errors.append("NEGATIVE_DEPOSIT_MONTHS")
    if rule.property_fee_yuan < 0:
        errors.append("NEGATIVE_PROPERTY_FEE")
    if rule.effective_to is not None and rule.effective_to < rule.effective_from:
        errors.append("EXPIRY_BEFORE_EFFECTIVE")
    if rule.effective_from < entry_date:
        errors.append("EFFECTIVE_BEFORE_ENTRY_DATE")
    if payment_method is not None and payment_method not in PAYMENT_COEFFICIENTS:
        errors.append("UNKNOWN_PAYMENT_METHOD")
    if payment_method in PAYMENT_MIN_MONTHS:
        actual = rule.min_months if lease_months is None else lease_months
        if actual < PAYMENT_MIN_MONTHS[payment_method]:
            errors.append("ANNUAL_PAYMENT_TERM_TOO_SHORT")
    return errors


ERROR_MESSAGES: Dict[str, str] = {
    "INVALID_PRODUCT_TYPE": "空间产品类型不在 6 个枚举值内",
    "INVALID_GRADE": "房源等级只能是 A / B / C",
    "INVALID_BILLING_UNIT": "计价单位不在 5 个枚举值内",
    "INVALID_STATUS": "状态只能是 草稿 / 生效 / 停用",
    "NON_POSITIVE_CATALOG_PRICE": "目录价必须大于 0",
    "CATALOG_CENTS_MISMATCH": "目录价（分，整数）必须等于 目录价（元）× 100",
    "MIN_MONTHS_BELOW_ONE": "最短租期不得小于 1 个月",
    "NEGATIVE_DEPOSIT_MONTHS": "押金月数不得为负",
    "NEGATIVE_PROPERTY_FEE": "物业费不得为负",
    "EXPIRY_BEFORE_EFFECTIVE": "失效日期不得早于生效日期",
    "EFFECTIVE_BEFORE_ENTRY_DATE": "生效日期不得早于录入日期",
    "UNKNOWN_PAYMENT_METHOD": "未知付款方式",
    "ANNUAL_PAYMENT_TERM_TOO_SHORT": "年付要求租期不少于 12 个月",
}


def describe_errors(errors: Sequence[str]) -> str:
    # 错误码 -> 可读说明，供导入接口直接回显给运营。
    return "; ".join(ERROR_MESSAGES.get(code, code) for code in errors)
