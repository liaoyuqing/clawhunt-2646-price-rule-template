"""价格规则核心纯函数单元测试（pytest，零第三方依赖除 pytest/openpyxl）。"""

from __future__ import annotations

import datetime as dt
from decimal import Decimal

import pytest

from tools.price_rules import (
    BILLING_UNITS,
    CATALOG_HEADERS,
    LONG_TERM_COEFFICIENTS,
    PAYMENT_COEFFICIENTS,
    PRODUCT_TYPES,
    RULE_STATUSES,
    PriceRule,
    conflict_priority_key,
    describe_errors,
    find_conflicts,
    intervals_overlap,
    long_term_coefficient,
    payment_coefficient,
    to_cents,
    transaction_unit_price_cents,
    validate_rule,
)

ENTRY_DATE = dt.date(2025, 12, 1)


def make_rule(**overrides) -> PriceRule:
    base = dict(
        rule_id="PR-001",
        site="北岸示例站",
        product_type="开放工位",
        grade="A",
        billing_unit="工位·月",
        catalog_yuan=Decimal("1280.00"),
        catalog_cents=128000,
        min_months=1,
        property_fee_yuan=Decimal("15.00"),
        deposit_months=2,
        effective_from=dt.date(2026, 1, 1),
        effective_to=dt.date(2026, 12, 31),
        status="生效",
        remark="",
    )
    base.update(overrides)
    return PriceRule(**base)


# ---------------------------------------------------------------- 枚举与表头

def test_enumerations_match_specification():
    assert PRODUCT_TYPES == ("开放工位", "固定工位", "独立办公室", "整层定制", "会议室", "活动场地")
    assert len(PRODUCT_TYPES) == 6
    assert BILLING_UNITS == ("工位·月", "平方米·月", "小时", "半天", "整天")
    assert RULE_STATUSES == ("草稿", "生效", "停用")


def test_catalog_headers_are_exactly_14_columns():
    assert len(CATALOG_HEADERS) == 14
    assert CATALOG_HEADERS[0] == "规则编号"
    assert CATALOG_HEADERS[6] == "目录价（分，整数）"
    assert CATALOG_HEADERS[13] == "备注"


def test_coefficient_values_match_specification():
    assert PAYMENT_COEFFICIENTS["月付"] == Decimal("1.00")
    assert PAYMENT_COEFFICIENTS["季付"] == Decimal("0.98")
    assert PAYMENT_COEFFICIENTS["半年付"] == Decimal("0.96")
    assert PAYMENT_COEFFICIENTS["年付"] == Decimal("0.93")
    assert LONG_TERM_COEFFICIENTS[12] == Decimal("0.95")
    assert LONG_TERM_COEFFICIENTS[24] == Decimal("0.92")


# ---------------------------------------------------------------- 取整口径

def test_to_cents_uses_half_up_not_bankers_rounding():
    # Python 内置 round(0.5) == 0（银行家舍入），本模块必须给 1。
    assert to_cents("0.005") == 1
    assert to_cents("0.015") == 2
    assert to_cents("0.125") == 13
    assert to_cents("1280.00") == 128000
    assert to_cents("0.00") == 0


def test_to_cents_rejects_nonsense_gracefully():
    with pytest.raises(Exception):
        to_cents("not-a-number")


# ---------------------------------------------------------------- 系数连乘

def test_payment_and_long_term_coefficients_are_multiplied_not_added():
    # 年付 0.93 × 长租 0.95 = 0.8835；若相加会得到 1.88。
    cents = transaction_unit_price_cents("1000.00", "年付", 12)
    assert cents == 88350
    additive = to_cents(Decimal("1000.00") * (Decimal("0.93") + Decimal("0.95")))
    assert cents != additive


def test_long_term_coefficient_picks_highest_matching_tier():
    assert long_term_coefficient(1) == Decimal("1.00")
    assert long_term_coefficient(11) == Decimal("1.00")
    assert long_term_coefficient(12) == Decimal("0.95")
    assert long_term_coefficient(23) == Decimal("0.95")
    assert long_term_coefficient(24) == Decimal("0.92")
    assert long_term_coefficient(36) == Decimal("0.92")


def test_unknown_payment_method_raises():
    with pytest.raises(KeyError):
        payment_coefficient("周付")


def test_transaction_price_matches_formula():
    # 1280 × 1.00 × 1.00 × (1 - 0.05) = 1216.00 元 -> 121600 分
    assert transaction_unit_price_cents("1280.00", "月付", 1, "0.05") == 121600
    # 168 × 0.98 × 0.95 × (1 - 0.10) = 140.7672 元 -> 14077 分（按分四舍五入）
    assert transaction_unit_price_cents("168.00", "季付", 12, "0.10") == 14077


def test_transaction_price_rounds_half_up_at_cent_boundary():
    # 0.005 元级别的边界：10.005 × 1.00 × 1.00 = 10.005 元 = 1000.5 分 -> 1001 分
    assert transaction_unit_price_cents("10.005", "月付", 1) == 1001


def test_discount_rate_out_of_range_rejected():
    with pytest.raises(ValueError):
        transaction_unit_price_cents("100.00", "月付", 1, "1.5")
    with pytest.raises(ValueError):
        transaction_unit_price_cents("100.00", "月付", 1, "-0.1")


# ---------------------------------------------------------------- 唯一性冲突判定

def test_same_dimension_overlapping_active_rows_is_conflict():
    a = make_rule(rule_id="PR-001")
    b = make_rule(rule_id="PR-002")
    conflicts = find_conflicts([a, b])
    assert len(conflicts) == 1
    assert conflicts[0]["rule_ids"] == ("PR-001", "PR-002")
    assert conflicts[0]["overlap"] == (dt.date(2026, 1, 1), dt.date(2026, 12, 31))


def test_same_dimension_adjacent_intervals_is_not_conflict():
    a = make_rule(rule_id="PR-003", effective_from=dt.date(2026, 1, 1), effective_to=dt.date(2026, 12, 31))
    b = make_rule(rule_id="PR-004", effective_from=dt.date(2027, 1, 1), effective_to=dt.date(2027, 12, 31))
    assert find_conflicts([a, b]) == []
    assert intervals_overlap(a, b) is False


def test_different_dimension_never_conflicts():
    a = make_rule(rule_id="PR-005", product_type="开放工位")
    b = make_rule(rule_id="PR-006", product_type="固定工位")
    assert find_conflicts([a, b]) == []


def test_draft_and_disabled_rows_do_not_occupy_active_window():
    a = make_rule(rule_id="PR-007", status="草稿")
    b = make_rule(rule_id="PR-008", status="停用")
    assert find_conflicts([a, b]) == []


def test_open_ended_expiry_treated_as_long_term():
    a = make_rule(rule_id="PR-009", effective_to=None)
    b = make_rule(rule_id="PR-010")
    conflicts = find_conflicts([a, b])
    assert len(conflicts) == 1


def test_conflict_authority_prefers_earlier_effective_date_then_smaller_rule_id():
    early = make_rule(rule_id="PR-020", effective_from=dt.date(2026, 1, 1))
    late = make_rule(rule_id="PR-011", effective_from=dt.date(2026, 6, 1))
    conflicts = find_conflicts([early, late])
    assert conflicts[0]["authoritative_rule_id"] == "PR-020"
    same_day_a = make_rule(rule_id="PR-013")
    same_day_b = make_rule(rule_id="PR-012")
    conflicts2 = find_conflicts([same_day_a, same_day_b])
    assert conflicts2[0]["authoritative_rule_id"] == "PR-012"
    assert conflict_priority_key(same_day_b) < conflict_priority_key(same_day_a)


def test_three_way_overlap_reports_two_conflict_pairs():
    rules = [make_rule(rule_id="PR-0%02d" % i) for i in (1, 2, 3)]
    conflicts = find_conflicts(rules)
    assert len(conflicts) == 3


# ---------------------------------------------------------------- 单行规则校验

def test_valid_rule_passes():
    assert validate_rule(make_rule(), entry_date=ENTRY_DATE) == []


def test_effective_date_before_entry_date_is_rejected():
    rule = make_rule(effective_from=dt.date(2025, 6, 1))
    errors = validate_rule(rule, entry_date=ENTRY_DATE)
    assert "EFFECTIVE_BEFORE_ENTRY_DATE" in errors


def test_expiry_before_effective_is_rejected():
    rule = make_rule(effective_from=dt.date(2026, 6, 1), effective_to=dt.date(2026, 1, 1))
    errors = validate_rule(rule, entry_date=ENTRY_DATE)
    assert "EXPIRY_BEFORE_EFFECTIVE" in errors


def test_annual_payment_requires_twelve_months():
    rule = make_rule(min_months=6)
    errors = validate_rule(rule, entry_date=ENTRY_DATE, payment_method="年付")
    assert "ANNUAL_PAYMENT_TERM_TOO_SHORT" in errors
    ok = make_rule(min_months=12)
    assert validate_rule(ok, entry_date=ENTRY_DATE, payment_method="年付") == []


def test_numeric_and_enum_violations_are_reported():
    rule = make_rule(
        product_type="共享厨房",
        grade="D",
        billing_unit="年",
        status="待审",
        catalog_yuan=Decimal("0"),
        catalog_cents=1,
        min_months=0,
        deposit_months=-1,
        property_fee_yuan=Decimal("-1.00"),
    )
    errors = validate_rule(rule, entry_date=ENTRY_DATE)
    for code in (
        "INVALID_PRODUCT_TYPE",
        "INVALID_GRADE",
        "INVALID_BILLING_UNIT",
        "INVALID_STATUS",
        "NON_POSITIVE_CATALOG_PRICE",
        "CATALOG_CENTS_MISMATCH",
        "MIN_MONTHS_BELOW_ONE",
        "NEGATIVE_DEPOSIT_MONTHS",
        "NEGATIVE_PROPERTY_FEE",
    ):
        assert code in errors
    assert "空间产品类型不在 6 个枚举值内" in describe_errors(errors)


def test_cents_mismatch_alone_is_reported():
    rule = make_rule(catalog_cents=127999)
    errors = validate_rule(rule, entry_date=ENTRY_DATE)
    assert errors == ["CATALOG_CENTS_MISMATCH"]

