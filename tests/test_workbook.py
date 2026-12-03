"""针对交付物 price_rule_template.xlsx 本身的断言（pytest + openpyxl）。

这些用例直接打开仓库根目录的 xlsx，校验工作表、14 列表头、下拉选项、
数值范围校验、日期先后校验、12 行示例与系数表数值。
"""

from __future__ import annotations

import datetime as dt
import os

from openpyxl import load_workbook

from tools.price_rules import (
    BILLING_UNITS,
    CATALOG_HEADERS,
    LONG_TERM_COEFFICIENTS,
    PAYMENT_COEFFICIENTS,
    PRODUCT_TYPES,
    RULE_STATUSES,
    to_cents,
)

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WORKBOOK = os.path.join(REPO_ROOT, "price_rule_template.xlsx")


def workbook():
    return load_workbook(WORKBOOK)


def test_workbook_exists_and_has_two_sheets():
    assert os.path.exists(WORKBOOK)
    wb = workbook()
    assert wb.sheetnames == ["目录价", "系数表"]


def test_catalog_sheet_has_exactly_14_verbatim_headers():
    ws = workbook()["目录价"]
    headers = [ws.cell(row=1, column=i).value for i in range(1, 15)]
    assert tuple(headers) == CATALOG_HEADERS
    assert ws.cell(row=1, column=15).value is None


def test_three_dropdown_validations_with_exact_options():
    ws = workbook()["目录价"]
    list_dvs = [dv for dv in ws.data_validations.dataValidation if dv.type == "list"]
    assert len(list_dvs) == 3
    found = {}
    for dv in list_dvs:
        formula = dv.formula1.strip(chr(39) + chr(34))
        for col, options in (
            ("C", ",".join(PRODUCT_TYPES)),
            ("E", ",".join(BILLING_UNITS)),
            ("M", ",".join(RULE_STATUSES)),
        ):
            if formula == options:
                found[col] = options
    assert found["C"] == ",".join(PRODUCT_TYPES)
    assert found["E"] == ",".join(BILLING_UNITS)
    assert found["M"] == ",".join(RULE_STATUSES)


def test_numeric_range_validations_exist():
    ws = workbook()["目录价"]
    decimal_dvs = [dv for dv in ws.data_validations.dataValidation if dv.type == "decimal"]
    assert len(decimal_dvs) == 4
    pairs = {(str(dv.sqref).split(":")[0][0], dv.operator, str(dv.formula1)) for dv in decimal_dvs}
    assert ("F", "greaterThan", "0") in pairs
    assert ("H", "greaterThanOrEqual", "1") in pairs
    assert ("I", "greaterThanOrEqual", "0") in pairs
    assert ("J", "greaterThanOrEqual", "0") in pairs


def test_date_order_and_cents_custom_validations_exist():
    ws = workbook()["目录价"]
    custom = [dv for dv in ws.data_validations.dataValidation if dv.type == "custom"]
    assert len(custom) == 2
    formulas = " ".join(str(dv.formula1) for dv in custom)
    assert "L2" in formulas and "K2" in formulas
    assert "G2" in formulas and "F2" in formulas


def test_conditional_formatting_marks_date_order_violation():
    ws = workbook()["目录价"]
    assert len(list(ws.conditional_formatting)) >= 1


def test_sample_rows_are_twelve_and_cover_all_product_types():
    ws = workbook()["目录价"]
    rows = []
    r = 2
    while ws.cell(row=r, column=1).value:
        rows.append([ws.cell(row=r, column=c).value for c in range(1, 15)])
        r += 1
    assert len(rows) == 12
    assert [row[0] for row in rows][:2] == ["PR-001", "PR-002"]
    types = {row[2] for row in rows}
    assert types == set(PRODUCT_TYPES)
    for product_type in PRODUCT_TYPES:
        assert sum(1 for row in rows if row[2] == product_type) == 2


def test_cents_column_is_integer_and_equals_yuan_times_100():
    ws = workbook()["目录价"]
    for r in range(2, 14):
        yuan = ws.cell(row=r, column=6).value
        cents = ws.cell(row=r, column=7).value
        assert isinstance(cents, int)
        assert cents == to_cents(yuan)


def test_sample_statuses_and_dates_are_consistent():
    ws = workbook()["目录价"]
    statuses = set()
    for r in range(2, 14):
        status = ws.cell(row=r, column=13).value
        statuses.add(status)
        assert status in RULE_STATUSES
        start = ws.cell(row=r, column=11).value
        end = ws.cell(row=r, column=12).value
        assert isinstance(start, (dt.datetime, dt.date))
        assert isinstance(end, (dt.datetime, dt.date))
        assert end >= start
    # 12 行示例里三种状态都出现，便于评审看到全部状态枚举。
    assert statuses == {"生效", "草稿", "停用"}


def test_sample_rows_use_only_fictional_site_names():
    ws = workbook()["目录价"]
    for r in range(2, 14):
        site = ws.cell(row=r, column=2).value
        assert site.endswith("示例站")


def test_coefficient_sheet_values():
    ws = workbook()["系数表"]
    rows = []
    r = 2
    while ws.cell(row=r, column=1).value:
        rows.append([ws.cell(row=r, column=c).value for c in range(1, 5)])
        r += 1
    assert len(rows) == 6
    payment = {row[1]: float(row[2]) for row in rows if row[0] == "付款方式系数"}
    for name, value in PAYMENT_COEFFICIENTS.items():
        assert payment[name] == float(value)
    long_term = {}
    for row in rows:
        if row[0] == "长租系数":
            long_term[int(str(row[1]).replace("满", "").replace("个月", "").strip())] = float(row[2])
    for months, value in LONG_TERM_COEFFICIENTS.items():
        assert long_term[months] == float(value)


def test_workbook_does_not_contain_real_company_markers():
    wb = workbook()
    forbidden = ("有限公司", "科技股份", "集团", "客户名称")
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            for value in row:
                if isinstance(value, str):
                    for token in forbidden:
                        assert token not in value
