"""统一执行检查命令并把真实输出落盘到 docs/checks/。

用法（仓库根目录执行）：
    python tools/record_checks.py

每个日志都包含：命令、cwd、退出码、真实 stdout/stderr。
日志末行是脚本自己打印的 summary 行，便于评审一眼定位。
"""

from __future__ import annotations

import io
import os
import subprocess
import sys
from contextlib import redirect_stdout

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CHECKS_DIR = os.path.join(REPO_ROOT, "docs", "checks")
PYTHON = sys.executable or "python"


def run_and_record(label, filename, argv):
    os.makedirs(CHECKS_DIR, exist_ok=True)
    out_path = os.path.join(CHECKS_DIR, filename)
    started = os.environ.get("SOURCE_DATE_EPOCH", "")
    # 强制子进程以 UTF-8 输出，避免 Windows 控制台代码页把中文写坏。
    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"
    env["PYTHONWARNINGS"] = "ignore"
    proc = subprocess.run(
        argv,
        cwd=REPO_ROOT,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env,
    )
    body = proc.stdout or ""
    if proc.stderr:
        body += "\n--- STDERR ---\n" + proc.stderr
    # 末行优先取 stdout 的最后一行非空行；stdout 为空时退回 stderr。
    last_line = ""
    for source in (proc.stdout or "", proc.stderr or ""):
        for line in reversed(source.splitlines()):
            if line.strip():
                last_line = line.strip()
                break
        if last_line:
            break
    header = [
        "# command : " + " ".join(argv),
        "# cwd     : " + REPO_ROOT.replace("\\", "/"),
        "# label   : " + label,
        "# exit    : " + str(proc.returncode),
    ]
    with io.open(out_path, "w", encoding="utf-8", newline="\n") as handle:
        handle.write("\n".join(header) + "\n")
        handle.write(body)
        if not body.endswith("\n"):
            handle.write("\n")
        handle.write("SUMMARY exit_code=" + str(proc.returncode) + " last_line=" + last_line + "\n")
    print("[" + label + "] " + " ".join(argv) + " -> exit=" + str(proc.returncode) + " last_line=" + last_line)
    return proc.returncode, last_line


def main():
    results = []
    results.append(run_and_record("regenerate workbook", "build-xlsx.log", [PYTHON, "tools/build_xlsx.py"]))
    results.append(run_and_record("workbook assertions", "check-workbook.log", [PYTHON, "tools/check_workbook.py"]))
    results.append(run_and_record("unit and workbook tests", "pytest-full.log", [PYTHON, "-m", "pytest", "tests", "-q"]))
    results.append(run_and_record("workbook dump", "workbook-dump.log", [PYTHON, "tools/dump_workbook.py"]))
    results.append(run_and_record("reverse control", "reverse-check.log", [PYTHON, "tools/reverse_check.py"]))
    codes = [code for code, _ in results]
    print("OVERALL exit_code=" + str(max(codes)))
    return 0 if all(code == 0 for code in codes) else 1


if __name__ == "__main__":
    sys.exit(main())
