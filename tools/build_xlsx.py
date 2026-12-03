"""生成《价格规则表模板》xlsx（两个工作表）。

用法（仓库根目录执行）：
    python tools/build_xlsx.py

产物：price_rule_template.xlsx
  工作表一「目录价」：恰好 14 列 + 12 行虚构示例 + 真实数据校验
  工作表二「系数表」：付款方式系数 4 条 + 长租系数 2 条

只依赖 openpyxl；本脚本不联网、不读取环境变量、不写入任何密钥。
"""

from __future__ import annotations

import datetime as dt
import os
import sys

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from price_rules import (  # noqa: E402
    BILLING_UNITS,
    CATALOG_HEADERS,
    LONG_TERM_COEFFICIENTS,
    PAYMENT_COEFFICIENTS,
    PRODUCT_TYPES,
    RULE_STATUSES,
)

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUTPUT_PATH = os.path.join(REPO_ROOT, "price_rule_template.xlsx")

CATALOG_SHEET = "目录价"
COEFF_SHEET = "系数表"

# 表头下方的可录入区域：第 2 行到第 501 行（12 行示例 + 490 行空白待录）。
FIRST_DATA_ROW = 2
LAST_DATA_ROW = 501

# 12 行虚构示例：每种空间产品类型各 2 行，覆盖全部 6 种类型；
# 站点、等级、计价单位均为虚构值，不含任何真实企业名称。
SAMPLE_ROWS = [
    ("PR-001", "北岸示例站", "开放工位", "A", "工位·月", 1280.00, 128000, 1, 15.00, 2, dt.date(2026, 1, 1), dt.date(2026, 12, 31), "生效", "虚构示例：北岸站开放工位 A 级月付基准价"),
    ("PR-002", "北岸示例站", "开放工位", "B", "工位·月", 880.00, 88000, 1, 15.00, 1, dt.date(2026, 1, 1), dt.date(2026, 12, 31), "生效", "虚构示例：北岸站开放工位 B 级月付基准价"),
    ("PR-003", "西溪示例站", "固定工位", "B", "工位·月", 1980.00, 198000, 3, 18.00, 2, dt.date(2026, 1, 1), dt.date(2026, 12, 31), "生效", "虚构示例：西溪站固定工位 B 级，年付需租满 12 个月"),
    ("PR-004", "西溪示例站", "固定工位", "B", "工位·月", 1980.00, 198000, 3, 18.00, 2, dt.date(2027, 1, 1), dt.date(2027, 12, 31), "生效", "虚构示例：与 PR-003 同维度但生效区间不相接，用于演示「同一时间只能有 1 条生效」"),
    ("PR-005", "滨江示例站", "独立办公室", "A", "平方米·月", 168.00, 16800, 6, 28.00, 3, dt.date(2026, 1, 15), dt.date(2026, 12, 31), "生效", "虚构示例：滨江站独立办公室 A 级"),
    ("PR-006", "滨江示例站", "独立办公室", "B", "平方米·月", 128.00, 12800, 6, 26.00, 2, dt.date(2026, 1, 15), dt.date(2026, 12, 31), "生效", "虚构示例：滨江站独立办公室 B 级"),
    ("PR-007", "云栖示例站", "整层定制", "C", "平方米·月", 96.00, 9600, 12, 30.00, 3, dt.date(2026, 3, 1), dt.date(2027, 2, 28), "生效", "虚构示例：云栖站整层定制 C 级，按年付口径拟定"),
    ("PR-008", "云栖示例站", "整层定制", "A", "平方米·月", 145.00, 14500, 12, 32.00, 6, dt.date(2026, 3, 1), dt.date(2027, 2, 28), "草稿", "虚构示例：整层定制 A 级报价待运营复核，暂置草稿"),
    ("PR-009", "北岸示例站", "会议室", "B", "小时", 68.00, 6800, 1, 0.00, 0, dt.date(2026, 1, 1), dt.date(2026, 12, 31), "生效", "虚构示例：北岸站会议室 B 级按小时计费"),
    ("PR-010", "北岸示例站", "会议室", "A", "半天", 480.00, 48000, 1, 0.00, 0, dt.date(2026, 1, 1), dt.date(2026, 12, 31), "生效", "虚构示例：北岸站会议室 A 级按半天计费"),
    ("PR-011", "西溪示例站", "活动场地", "C", "整天", 3600.00, 360000, 1, 0.00, 1, dt.date(2026, 4, 1), dt.date(2026, 12, 31), "生效", "虚构示例：西溪站活动场地 C 级按整天计费"),
    ("PR-012", "西溪示例站", "活动场地", "A", "整天", 6800.00, 680000, 1, 0.00, 2, dt.date(2026, 4, 1), dt.date(2026, 12, 31), "停用", "虚构示例：整场活动停用，保留历史价目以备追溯"),
]

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
THIN = Side(style="thin", color="B7C4D2")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
COLUMN_WIDTHS = [12, 14, 14, 10, 14, 14, 18, 14, 20, 12, 14, 14, 10, 46]


def _style_header(ws, headers):
    for idx, name in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=idx, value=name)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[1].height = 34
    for idx, width in enumerate(COLUMN_WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width


def _build_catalog_sheet(wb):
    ws = wb.create_sheet(CATALOG_SHEET)
    _style_header(ws, CATALOG_HEADERS)

    for offset, row in enumerate(SAMPLE_ROWS):
        r = FIRST_DATA_ROW + offset
        for idx, value in enumerate(row, start=1):
            cell = ws.cell(row=r, column=idx, value=value)
            cell.border = BORDER
            cell.alignment = Alignment(vertical="center")
            if idx == 6:
                cell.number_format = "#,##0.00"
            elif idx == 7:
                cell.number_format = "#,##0"
            elif idx == 9:
                cell.number_format = "#,##0.00"
            elif idx in (11, 12):
                cell.number_format = "yyyy-mm-dd"

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:N13"

    # --- 三种下拉（数据校验），必须真做 ---
    dropdowns = [
        ("C", "空间产品类型", ",".join(PRODUCT_TYPES)),
        ("E", "计价单位", ",".join(BILLING_UNITS)),
        ("M", "状态", ",".join(RULE_STATUSES)),
    ]
    for col, title, options in dropdowns:
        dv = DataValidation(
            type="list",
            formula1='"' + options + '"',
            allow_blank=True,
            showErrorMessage=True,
            showInputMessage=True,
            errorStyle="stop",
            errorTitle="非法取值",
            error=title + " 只能取下拉列表中的值",
            promptTitle=title,
            prompt="从下拉列表中选择：" + options,
        )
        ws.add_data_validation(dv)
        dv.add(col + str(FIRST_DATA_ROW) + ":" + col + str(LAST_DATA_ROW))

    # --- 数值范围校验 ---
    numeric_rules = [
        ("F", "decimal", "greaterThan", "0", "目录价必须大于 0"),
        ("H", "decimal", "greaterThanOrEqual", "1", "最短租期不得小于 1 个月"),
        ("I", "decimal", "greaterThanOrEqual", "0", "物业费不得为负"),
        ("J", "decimal", "greaterThanOrEqual", "0", "押金月数不得为负"),
    ]
    for col, dv_type, operator, formula1, message in numeric_rules:
        dv = DataValidation(
            type=dv_type,
            operator=operator,
            formula1=formula1,
            allow_blank=True,
            showErrorMessage=True,
            errorStyle="stop",
            errorTitle="取值越界",
            error=message,
        )
        ws.add_data_validation(dv)
        dv.add(col + str(FIRST_DATA_ROW) + ":" + col + str(LAST_DATA_ROW))

    # --- 失效日期 >= 生效日期（公式校验 + 条件格式双保险）---
    dv_date = DataValidation(
        type="custom",
        formula1='OR($L2="",$L2>=$K2)',
        allow_blank=True,
        showErrorMessage=True,
        errorStyle="stop",
        errorTitle="日期先后错误",
        error="失效日期不得早于生效日期",
        promptTitle="日期先后",
        prompt="失效日期必须晚于或等于生效日期；长期有效可留空",
    )
    ws.add_data_validation(dv_date)
    dv_date.add("L" + str(FIRST_DATA_ROW) + ":L" + str(LAST_DATA_ROW))

    # --- 目录价（分，整数）必须等于 元 × 100 且为整数 ---
    dv_cents = DataValidation(
        type="custom",
        formula1='OR($G2="",AND(ISNUMBER($G2),MOD($G2,1)=0,$G2=ROUND($F2*100,0)))',
        allow_blank=True,
        showErrorMessage=True,
        errorStyle="stop",
        errorTitle="分金额不一致",
        error="目录价（分，整数）必须等于 目录价（元）× 100",
    )
    ws.add_data_validation(dv_cents)
    dv_cents.add("G" + str(FIRST_DATA_ROW) + ":G" + str(LAST_DATA_ROW))

    # --- 条件格式：失效日期早于生效日期时整行标红 ---
    red_fill = PatternFill("solid", fgColor="FFC7CE")
    ws.conditional_formatting.add(
        "A" + str(FIRST_DATA_ROW) + ":N" + str(LAST_DATA_ROW),
        FormulaRule(formula=["AND($K2<>\"\",$L2<>\"\",$L2<$K2)"], fill=red_fill),
    )
    return ws


def _build_coefficient_sheet(wb):
    ws = wb.create_sheet(COEFF_SHEET)
    headers = ("系数类别", "档位", "系数", "适用说明")
    for idx, name in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=idx, value=name)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 56

    rows = []
    payment_notes = {
        "月付": "按月结算，无付款方式折扣",
        "季付": "按季结算，系数 0.98",
        "半年付": "按半年结算，系数 0.96",
        "年付": "按年结算，系数 0.93；要求租期不少于 12 个月",
    }
    for name, value in PAYMENT_COEFFICIENTS.items():
        rows.append(("付款方式系数", name, float(value), payment_notes[name]))
    long_notes = {
        12: "租期满 12 个月适用；与付款方式系数连乘",
        24: "租期满 24 个月适用；与付款方式系数连乘",
    }
    for months, value in sorted(LONG_TERM_COEFFICIENTS.items()):
        rows.append(("长租系数", "满 " + str(months) + " 个月", float(value), long_notes[months]))

    for offset, row in enumerate(rows):
        r = 2 + offset
        for idx, value in enumerate(row, start=1):
            cell = ws.cell(row=r, column=idx, value=value)
            cell.border = BORDER
            if idx == 3:
                cell.number_format = "0.00"
    ws.freeze_panes = "A2"
    return ws


def build(path=OUTPUT_PATH):
    wb = Workbook()
    wb.remove(wb.active)
    _build_catalog_sheet(wb)
    _build_coefficient_sheet(wb)
    wb.save(path)
    return path


if __name__ == "__main__":
    out = build()
    print("WROTE " + out + " bytes=" + str(os.path.getsize(out)))
