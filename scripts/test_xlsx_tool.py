#!/usr/bin/env python3
"""xlsx-workbench 自测：生成、体检、清洗、分析、审计、转换各一条用例。
运行: python3 scripts/test_xlsx_tool.py
全部通过时打印「全部通过」并以 0 退出。
"""
import csv
import json
import subprocess
import sys
import tempfile
from pathlib import Path

TOOL = Path(__file__).with_name("xlsx_tool.py")
FAILED = []


def run(*args):
    r = subprocess.run([sys.executable, str(TOOL)] + list(args),
                       capture_output=True, text=True)
    return r


def check(name, cond, detail=""):
    status = "通过" if cond else "失败"
    print("[%s] %s %s" % (status, name, detail))
    if not cond:
        FAILED.append(name)


def main():
    tmp = Path(tempfile.mkdtemp(prefix="xlsx_test_"))

    # 用例1 demo 生成与自检
    demo = tmp / "demo.xlsx"
    r = run("demo", "-o", str(demo), "--json")
    data = json.loads(r.stdout) if r.returncode == 0 else {}
    check("demo 生成报表", r.returncode == 0 and data.get("ok") is True, r.stderr[-200:])

    # 用例2 inspect 体检
    r = run("inspect", str(demo), "--json")
    data = json.loads(r.stdout) if r.returncode == 0 else {}
    sheet = (data.get("sheets") or [{}])[0]
    check("inspect 识别表头与公式",
          sheet.get("header_row") == 2 and sheet.get("formula_cells", 0) >= 10,
          "header_row=%s formulas=%s" % (sheet.get("header_row"), sheet.get("formula_cells")))

    # 用例3 造一张脏表再清洗
    dirty = tmp / "dirty.csv"
    with open(dirty, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["地区", "金额", "日期"])
        w.writerow([" 华东 ", "￥1,200.50", "2026/01/05"])
        w.writerow(["华北", "800", "2026-01-06"])
        w.writerow([" 华东 ", "￥1,200.50", "2026/01/05"])
        w.writerow(["", "", ""])
    dirty_xlsx = tmp / "dirty.xlsx"
    r = run("convert", str(dirty), "--to", "xlsx", "-o", str(dirty_xlsx))
    check("convert csv→xlsx", r.returncode == 0 and dirty_xlsx.exists(), r.stderr[-200:])

    cleaned = tmp / "cleaned.xlsx"
    r = run("clean", str(dirty_xlsx), "-o", str(cleaned), "--dedupe", "--json")
    data = json.loads(r.stdout) if r.returncode == 0 else {}
    check("clean 去重并另存", r.returncode == 0 and cleaned.exists() and data.get("rows_out") == 2,
          "rows_out=%s" % data.get("rows_out"))

    # 用例4 analyze 汇总
    r = run("analyze", str(cleaned), "--group-by", "地区", "--sum", "金额", "--json")
    data = json.loads(r.stdout) if r.returncode == 0 else {}
    total = data.get("total")
    check("analyze 汇总金额", total is not None and abs(total - 2000.50) < 0.01, "total=%s" % total)

    # 用例5 build 生成带公式报表
    report = tmp / "report.xlsx"
    r = run("build", str(dirty), "-o", str(report), "--title", "测试报表",
            "--group-by", "地区", "--sum", "金额", "--chart", "bar", "--json")
    data = json.loads(r.stdout) if r.returncode == 0 else {}
    check("build 生成报表", r.returncode == 0 and report.exists() and data.get("total_row"),
          r.stderr[-200:])

    # 用例6 audit 公式审计（干净报表应无发现）
    r = run("audit", str(report), "--json")
    data = json.loads(r.stdout) if r.returncode == 0 else {}
    check("audit 无报错公式", data.get("formula_cells", 0) > 0 and data.get("findings") == [],
          "findings=%s" % data.get("findings"))

    # 用例7 convert xlsx→csv
    outdir = tmp / "csvout"
    r = run("convert", str(report), "--to", "csv", "--outdir", str(outdir), "--json")
    data = json.loads(r.stdout) if r.returncode == 0 else {}
    check("convert xlsx→csv", r.returncode == 0 and len(data.get("converted") or []) >= 1,
          r.stderr[-200:])

    print("\n结果：%s（失败 %d 项）" % ("全部通过" if not FAILED else "有失败", len(FAILED)))
    return 1 if FAILED else 0


if __name__ == "__main__":
    sys.exit(main())
