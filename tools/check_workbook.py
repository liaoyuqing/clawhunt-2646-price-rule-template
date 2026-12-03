"""校验《价格规则表模板》xlsx 是否满足交付口径。

用法（仓库根目录执行）：
    python tools/check_workbook.py

断言项：
  1. 两个工作表名逐字为「目录价」「系数表」
  2. 「目录价」表头恰好 14 列且逐字匹配
  3. 三种下拉存在且选项集合正确（产品类型 / 计价单位 / 状态）
  4. 数值范围校验与日期先后校验存在
  5. 示例数据 12 行
  6. 6 种空间产品类型全覆盖，每种 2 行
  7. 「目录价（分，整数）」是整数且等于 元 × 100
  8. 系数表数值逐个匹配（付款方式 4 条 + 长租 2 条）
  9. 示例数据本身通过业务规则校验（无生效区间冲突、年付租期达标等）

全部通过时末行输出 RESULT=PASS；任一失败输出 RESULT=FAIL 并以退出码 1 结束。
"""

from __future__ import annotations

import os
import sys

import datetime as dtmod

from openpyxl import load_workbook

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from price_rules import (  # noqa: E402
    BILLING_UNITS,
    CATALOG_HEADERS,
    LONG_TERM_COEFFICIENTS,
    PAYMENT_COEFFICIENTS,
    PRODUCT_TYPES,
    RULE_STATUSES,
    PriceRule,
    find_conflicts,
    to_cents,
    validate_rule,
)

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WORKBOOK_PATH = os.path.join(REPO_ROOT, "price_rule_template.xlsx")

CATALOG_SHEET = "目录价"
COEFF_SHEET = "系数表"
SAMPLE_ROW_COUNT = 12

FAILURES = []
CHECKS = 0


def check(label: str, condition: bool, detail: str = "") -> bool:
    global CHECKS
    CHECKS += 1
    if condition:
        print("PASS  " + label)
    else:
        msg = label + (" | " + detail if detail else "")
        FAILURES.append(msg)
        print("FAIL  " + msg)
    return bool(condition)


def _validation_formulas(ws):
    out = []
    for dv in ws.data_validations.dataValidation:
        out.append(
            {
                "type": dv.type,
                "operator": dv.operator,
                "formula1": dv.formula1,
                "sqref": str(dv.sqref),
            }
        )
    return out


def _parse_date(value):
    # openpyxl 对日期单元格返回 datetime，需要归一化成 date。
    if value is None:
        return None
    if isinstance(value, dtmod.datetime):
        return value.date()
    if isinstance(value, dtmod.date):
        return value
    return dtmod.datetime.strptime(str(value), "%Y-%m-%d").date()


def check_workbook(path: str = WORKBOOK_PATH) -> int:
    wb = load_workbook(path)

    # 1. 工作表名
    check("sheet names == [目录价, 系数表]", wb.sheetnames == [CATALOG_SHEET, COEFF_SHEET], str(wb.sheetnames))
    if CATALOG_SHEET not in wb.sheetnames or COEFF_SHEET not in wb.sheetnames:
        print("RESULT=FAIL")
        return 1

    ws = wb[CATALOG_SHEET]
    coe = wb[COEFF_SHEET]

    # 2. 表头 14 列逐字
    headers = [ws.cell(row=1, column=i + 1).value for i in range(len(CATALOG_HEADERS))]
    check("catalog header 14 columns verbatim", tuple(headers) == CATALOG_HEADERS, repr(headers))
    extra = ws.cell(row=1, column=len(CATALOG_HEADERS) + 1).value
    check("catalog header has no 15th column", extra is None, repr(extra))

    # 3. 三种下拉
    dvs = _validation_formulas(ws)
    list_dvs = [d for d in dvs if d["type"] == "list"]
    check("three list data validations present", len(list_dvs) == 3, str(len(list_dvs)))
    expected_lists = {
        "C": ",".join(PRODUCT_TYPES),
        "E": ",".join(BILLING_UNITS),
        "M": ",".join(RULE_STATUSES),
    }
    for col, expected in expected_lists.items():
        hit = [d for d in list_dvs if str(d["sqref"]).startswith(col + "2")]
        ok = False
        detail = ""
        for d in hit:
            formula = (d["formula1"] or "").strip("'" + chr(34))
            if formula == expected:
                ok = True
                break
            detail = formula
        check("list validation on column " + col + " with exact options", ok, detail)

    # 4. 数值范围 + 日期先后 + 分金额一致性校验
    decimal_dvs = [d for d in dvs if d["type"] == "decimal"]
    check("four decimal range validations present", len(decimal_dvs) == 4, str(len(decimal_dvs)))
    numeric_expect = {
        "F": ("greaterThan", "0"),
        "H": ("greaterThanOrEqual", "1"),
        "I": ("greaterThanOrEqual", "0"),
        "J": ("greaterThanOrEqual", "0"),
    }
    for col, (operator, formula1) in numeric_expect.items():
        hit = [d for d in decimal_dvs if str(d["sqref"]).startswith(col + "2")]
        ok = any(d["operator"] == operator and str(d["formula1"]) == formula1 for d in hit)
        check("range validation on column " + col + " " + operator + " " + formula1, ok, str(hit))
    custom_dvs = [d for d in dvs if d["type"] == "custom"]
    check("two custom validations present (date order + cents)", len(custom_dvs) == 2, str(len(custom_dvs)))
    date_dv = [d for d in custom_dvs if "L2" in str(d["formula1"]) or "K2" in str(d["formula1"])]
    check("date order custom validation present", len(date_dv) >= 1, str(custom_dvs))
    cents_dv = [d for d in custom_dvs if "G2" in str(d["formula1"])]
    check("cents consistency custom validation present", len(cents_dv) >= 1, str(custom_dvs))
    cf_ranges = list(ws.conditional_formatting)
    check("conditional formatting for date order present", len(cf_ranges) >= 1, str(len(cf_ranges)))

    # 5. 示例 12 行
    rows = []
    r = 2
    while ws.cell(row=r, column=1).value:
        rows.append([ws.cell(row=r, column=c).value for c in range(1, 15)])
        r += 1
    check("sample rows == 12", len(rows) == SAMPLE_ROW_COUNT, str(len(rows)))

    # 6. 6 种产品类型全覆盖，每种 2 行
    from collections import Counter

    counts = Counter(row[2] for row in rows)
    missing = [p for p in PRODUCT_TYPES if counts.get(p, 0) == 0]
    check("all 6 product types covered", not missing, "missing=" + str(missing))
    check("each product type has exactly 2 rows", all(counts.get(p, 0) == 2 for p in PRODUCT_TYPES), str(dict(counts)))

    # 7. 分金额整数且 = 元 × 100
    cents_ok = True
    cents_detail = ""
    for row in rows:
        yuan = row[5]
        cents = row[6]
        if not isinstance(cents, int) or cents != to_cents(yuan):
            cents_ok = False
            cents_detail = "rule=" + str(row[0]) + " yuan=" + str(yuan) + " cents=" + str(cents)
            break
    check("catalog cents integer equals yuan * 100", cents_ok, cents_detail)

    # 8. 系数表数值
    coe_rows = []
    r = 2
    while coe.cell(row=r, column=1).value:
        coe_rows.append([coe.cell(row=r, column=c).value for c in range(1, 5)])
        r += 1
    check("coefficient sheet rows == 6", len(coe_rows) == 6, str(len(coe_rows)))
    payment_found = {
        row[1]: row[2] for row in coe_rows if row[0] == "付款方式系数"
    }
    for name, value in PAYMENT_COEFFICIENTS.items():
        got = payment_found.get(name)
        ok = got is not None and abs(float(got) - float(value)) < 1e-9
        check("payment coefficient " + name + " == " + str(value), ok, str(got))
    long_found = {}
    for row in coe_rows:
        if row[0] == "长租系数":
            long_found[int(str(row[1]).replace("满", "").replace("个月", "").strip())] = row[2]
    for months, value in LONG_TERM_COEFFICIENTS.items():
        got = long_found.get(months)
        ok = got is not None and abs(float(got) - float(value)) < 1e-9
        check("long term coefficient " + str(months) + " == " + str(value), ok, str(got))

    # 9. 示例数据通过业务规则校验
    from decimal import Decimal

    rules = []
    for row in rows:
        rules.append(
            PriceRule(
                rule_id=row[0],
                site=row[1],
                product_type=row[2],
                grade=row[3],
                billing_unit=row[4],
                catalog_yuan=Decimal(str(row[5])),
                catalog_cents=int(row[6]),
                min_months=int(row[7]),
                property_fee_yuan=Decimal(str(row[8])),
                deposit_months=int(row[9]),
                effective_from=_parse_date(row[10]),
                effective_to=_parse_date(row[11]),
                status=row[12],
                remark=row[13] or "",
            )
        )
    entry_date = dtmod.date(2025, 12, 1)
    rule_errors = []
    for rule in rules:
        errs = validate_rule(rule, entry_date=entry_date)
        if errs:
            rule_errors.append(rule.rule_id + ":" + ",".join(errs))
    check("sample rows pass business rule validation", not rule_errors, "; ".join(rule_errors))

    conflicts = find_conflicts(rules)
    check("no active-interval conflict in sample rows", not conflicts, str(conflicts))

    rule_ids = [row[0] for row in rows]
    check("rule ids start at PR-001 and are unique", rule_ids[0] == "PR-001" and len(set(rule_ids)) == 12, str(rule_ids))

    # 10. 不得出现真实企业名（虚构站点白名单）
    sites = {row[1] for row in rows}
    ok_sites = all(site.endswith("示例站") for site in sites)
    check("all sample sites are fictional (示例站 suffix)", ok_sites, str(sorted(sites)))

    print("CHECKS_TOTAL=" + str(CHECKS) + " FAILURES=" + str(len(FAILURES)))
    if FAILURES:
        print("RESULT=FAIL")
        return 1
    print("RESULT=PASS")
    return 0


if __name__ == "__main__":
    sys.exit(check_workbook())
