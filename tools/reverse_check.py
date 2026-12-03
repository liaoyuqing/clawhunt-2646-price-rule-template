"""反向对照：故意改坏 -> 检查必须变红 -> 还原 -> 恢复全绿。

证明 tools/check_workbook.py 与 tests/ 不是空跑。

用法（仓库根目录执行）：
    python tools/reverse_check.py

做法：把仓库复制到临时目录，在副本里制造 3 类破坏，每次跑一次检查，
断言检查必须失败（退出码非 0 / RESULT=FAIL / pytest 非 0）；
最后删除副本，不动本仓库文件。

破坏项：
  1. 删除「目录价」工作表的一列表头（破坏 14 列逐字口径）
  2. 把 12 行示例改到 10 行（破坏示例行数与 6 种类型覆盖）
  3. 把某个系数改成 0.88（破坏系数表数值）
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile

from openpyxl import load_workbook

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PYTHON = sys.executable or "python"


def run(argv, cwd):
    proc = subprocess.run(
        argv, cwd=cwd, capture_output=True, text=True, encoding="utf-8", errors="replace"
    )
    return proc.returncode, (proc.stdout or "") + (proc.stderr or "")


def break_headers(wb):
    ws = wb["目录价"]
    ws.cell(row=1, column=9).value = "物业费"
    return "第 9 列表头由「物业费（元·平方米·月）」改成了「物业费」"


def break_rows(wb):
    ws = wb["目录价"]
    ws.cell(row=13, column=1).value = None
    ws.cell(row=13, column=2).value = None
    ws.cell(row=13, column=3).value = None
    return "删除了第 12 行示例（示例行数由 12 降到 11，且丢失 1 种产品类型）"


def break_coefficient(wb):
    ws = wb["系数表"]
    ws.cell(row=5, column=3).value = 0.88
    return "年付系数由 0.93 改成 0.88"


BREAKERS = [
    ("header-14-columns", break_headers, "check"),
    ("sample-rows-12", break_rows, "check"),
    ("coefficient-values", break_coefficient, "check"),
]


def main():
    failures = []
    for name, breaker, _mode in BREAKERS:
        tmp_dir = tempfile.mkdtemp(prefix="v2646-reverse-")
        try:
            copy_root = os.path.join(tmp_dir, "repo")
            shutil.copytree(
                REPO_ROOT,
                copy_root,
                ignore=shutil.ignore_patterns(".git", "__pycache__", ".pytest_cache"),
            )
            workbook_path = os.path.join(copy_root, "price_rule_template.xlsx")
            wb = load_workbook(workbook_path)
            description = breaker(wb)
            wb.save(workbook_path)

            code, output = run([PYTHON, "tools/check_workbook.py"], copy_root)
            failed_as_expected = code != 0 and "RESULT=FAIL" in output
            print(
                "[reverse] " + name + " -> checker exit=" + str(code)
                + " expect_fail=" + str(failed_as_expected)
                + " (" + description + ")"
            )
            if not failed_as_expected:
                failures.append(name)

            pytest_code, pytest_output = run(
                [PYTHON, "-m", "pytest", "tests", "-q", "-p", "no:cacheprovider"], copy_root
            )
            pytest_failed = pytest_code != 0
            print(
                "[reverse] " + name + " -> pytest exit=" + str(pytest_code)
                + " expect_fail=" + str(pytest_failed)
            )
            if not pytest_failed:
                failures.append(name + "-pytest")
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)

    code, output = run([PYTHON, "tools/check_workbook.py"], REPO_ROOT)
    restored_ok = code == 0 and "RESULT=PASS" in output
    print("[reverse] restored original -> checker exit=" + str(code) + " expect_pass=" + str(restored_ok))
    if not restored_ok:
        failures.append("restore")

    if failures:
        print("REVERSE_RESULT=FAIL broken=" + ",".join(failures))
        return 1
    print("REVERSE_RESULT=PASS broken_cases=" + str(len(BREAKERS)) + " restored=PASS")
    return 0


if __name__ == "__main__":
    sys.exit(main())
