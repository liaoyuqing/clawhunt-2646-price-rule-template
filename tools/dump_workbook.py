"""把 price_rule_template.xlsx 两个工作表的单元格内容 dump 成文本，便于评审肉眼核对。

用法（仓库根目录执行）：
    python tools/dump_workbook.py > docs/checks/workbook-dump.log
"""

from __future__ import annotations

import datetime as dt
import os

from openpyxl import load_workbook

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WORKBOOK = os.path.join(REPO_ROOT, "price_rule_template.xlsx")


def fmt(value):
    if value is None:
        return ""
    if isinstance(value, dt.datetime):
        return value.date().isoformat()
    if isinstance(value, dt.date):
        return value.isoformat()
    if isinstance(value, float):
        return "%.2f" % value
    return str(value)


def dump():
    wb = load_workbook(WORKBOOK)
    for ws in wb.worksheets:
        print("=== SHEET: " + ws.title + " (rows=" + str(ws.max_row) + " cols=" + str(ws.max_column) + ") ===")
        for r in range(1, ws.max_row + 1):
            values = [fmt(ws.cell(row=r, column=c).value) for c in range(1, ws.max_column + 1)]
            if not any(values):
                continue
            print("R" + str(r).rjust(3, "0") + " | " + " | ".join(values))
        print("")
    print("=== DATA VALIDATIONS (目录价) ===")
    ws = wb["目录价"]
    for dv in ws.data_validations.dataValidation:
        print(
            "type=" + str(dv.type)
            + " operator=" + str(dv.operator)
            + " formula1=" + str(dv.formula1)
            + " sqref=" + str(dv.sqref)
        )
    print("")
    print("=== CONDITIONAL FORMATTING (目录价) ===")
    for cf in ws.conditional_formatting:
        for rule in cf.rules:
            print("sqref=" + str(cf.sqref) + " type=" + str(rule.type) + " formula=" + str(rule.formula))


if __name__ == "__main__":
    dump()
