#!/usr/bin/env python3
"""xlsx_tool.py - Excel 电子表格工作台命令行工具（原创实现）

子命令: inspect 体检 / clean 清洗 / analyze 汇总 / build 做报表 /
        audit 公式审计 / convert 转换 / demo 演示自检
仅依赖 Python 标准库 + openpyxl。写操作默认另存新文件，不覆盖源文件。
"""
import argparse
import csv
import json
import re
import sys
from collections import Counter, OrderedDict
from datetime import datetime, date
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

DATE_PATTERNS = [
    "%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y%m%d",
    "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S",
    "%d/%m/%Y", "%m/%d/%Y",
]
NUM_RE = re.compile(r"^[+-]?[\d,]*\.?\d+$")
MONEY_RE = re.compile(r"^[￥¥$€£]?\s*([+-]?[\d,]*\.?\d+)\s*(元|块)?$")


def parse_number(text):
    if text is None:
        return None
    if isinstance(text, (int, float)) and not isinstance(text, bool):
        return text
    s = str(text).strip()
    if not s:
        return None
    if s.endswith("%"):
        inner = s[:-1].strip()
        if NUM_RE.match(inner):
            return float(inner.replace(",", "")) / 100.0
        return None
    m = MONEY_RE.match(s)
    if m:
        try:
            return float(m.group(1).replace(",", ""))
        except ValueError:
            return None
    if NUM_RE.match(s):
        try:
            return float(s.replace(",", ""))
        except ValueError:
            return None
    return None


def parse_date(text):
    if isinstance(text, (datetime, date)):
        return text
    if text is None:
        return None
    s = str(text).strip()
    if not s:
        return None
    for pat in DATE_PATTERNS:
        try:
            return datetime.strptime(s, pat).date()
        except ValueError:
            continue
    return None


def display_width(value):
    s = "" if value is None else str(value)
    return sum(2 if ord(ch) > 0x2E7F else 1 for ch in s)


def emit(obj, as_json, human_lines=None):
    if as_json or not human_lines:
        print(json.dumps(obj, ensure_ascii=False, indent=2, default=str))
    else:
        print("\n".join(human_lines))


def pick_sheet(wb, name):
    if name:
        if name not in wb.sheetnames:
            raise SystemExit("错误：工作表「%s」不存在，可选：%s" % (name, wb.sheetnames))
        return wb[name]
    return wb[wb.sheetnames[0]]


def find_header_row(ws, max_scan=10):
    best_row, best_score = 1, -1
    for r in range(1, min(ws.max_row, max_scan) + 1):
        vals = [c.value for c in ws[r] if c.value not in (None, "")]
        if not vals:
            continue
        text_ratio = sum(1 for v in vals if isinstance(v, str)) / len(vals)
        score = len(vals) + text_ratio
        if score > best_score:
            best_row, best_score = r, score
    return best_row


def read_table(ws, header_row=None):
    header_row = header_row or find_header_row(ws)
    headers = []
    for c in ws[header_row]:
        headers.append(str(c.value).strip() if c.value not in (None, "") else "列%d" % c.column)
    rows = []
    for r in range(header_row + 1, ws.max_row + 1):
        vals = [c.value for c in ws[r]]
        if all(v in (None, "") for v in vals):
            continue
        rows.append({headers[i]: vals[i] for i in range(len(headers))})
    return headers, rows, header_row
# ---------- inspect ----------

def cmd_inspect(args):
    wb = load_workbook(args.file, data_only=False)
    report = {"file": args.file, "sheets": []}
    lines = ["文件：%s" % args.file, "工作表：%s" % wb.sheetnames]
    names = [args.sheet] if args.sheet else wb.sheetnames
    for name in names:
        ws = wb[name]
        headers, rows, header_row = read_table(ws)
        formula_cells = 0
        error_cells = []
        for row in ws.iter_rows():
            for c in row:
                if c.data_type == "f":
                    formula_cells += 1
                    v = str(c.value or "")
                    if any(e in v for e in ("#REF!", "#VALUE!", "#NAME?", "#DIV/0!")):
                        error_cells.append(c.coordinate)
        empty_by_col = {}
        for h in headers:
            empty_by_col[h] = sum(1 for r in rows if r.get(h) in (None, ""))
        seen, dup = set(), 0
        for r in rows:
            key = tuple(str(r.get(h, "")) for h in headers)
            if key in seen:
                dup += 1
            seen.add(key)
        info = {
            "name": name, "max_row": ws.max_row, "max_column": ws.max_column,
            "header_row": header_row, "headers": headers, "data_rows": len(rows),
            "merged_cells": [str(m) for m in ws.merged_cells.ranges],
            "formula_cells": formula_cells, "formula_errors": error_cells,
            "empty_by_column": {k: v for k, v in empty_by_col.items() if v},
            "duplicate_rows": dup,
            "freeze_panes": str(ws.freeze_panes) if ws.freeze_panes else None,
        }
        report["sheets"].append(info)
        lines.append("\n【%s】%d 行 × %d 列，表头在第 %d 行，数据 %d 行" % (name, ws.max_row, ws.max_column, header_row, len(rows)))
        lines.append("  列：%s" % "、".join(headers))
        lines.append("  合并单元格：%s；公式：%d 个%s" % (info["merged_cells"] or "无", formula_cells, ("；公式报错：%s" % error_cells) if error_cells else ""))
        lines.append("  空值列：%s；完全重复行：%d" % (info["empty_by_column"] or "无", dup))
    emit(report, args.json, lines)
    return 0


# ---------- clean ----------

def cmd_clean(args):
    wb = load_workbook(args.file)
    ws = pick_sheet(wb, args.sheet)
    headers, rows, header_row = read_table(ws)
    stats = {"trimmed_cells": 0, "numbers_converted": 0, "dates_converted": 0,
             "empty_rows_removed": 0, "duplicate_rows_removed": 0}
    cleaned = []
    seen = set()
    for r in rows:
        new = {}
        for h in headers:
            v = r.get(h)
            if isinstance(v, str):
                t = v.strip()
                if t != v:
                    stats["trimmed_cells"] += 1
                v = t
                if t == "":
                    v = None
                else:
                    num = parse_number(t)
                    if num is not None and ("," in t or t[0] in "￥¥$€£" or t.endswith("%") or t.endswith("元")):
                        v = num
                        stats["numbers_converted"] += 1
                    else:
                        d = parse_date(t)
                        if d is not None and re.search(r"[-/.]", t):
                            v = d
                            stats["dates_converted"] += 1
            new[h] = v
        if all(v in (None, "") for v in new.values()):
            stats["empty_rows_removed"] += 1
            continue
        if args.dedupe:
            key = tuple(str(new.get(h, "")) for h in headers)
            if key in seen:
                stats["duplicate_rows_removed"] += 1
                continue
            seen.add(key)
        cleaned.append(new)
    out = args.output or str(Path(args.file).with_name(Path(args.file).stem + "_clean.xlsx"))
    nwb = Workbook()
    nws = nwb.active
    nws.title = ws.title
    write_table(nws, headers, cleaned, title=None)
    for name in wb.sheetnames:
        if name == ws.title:
            continue
        src = wb[name]
        dst = nwb.create_sheet(name)
        for row in src.iter_rows(values_only=True):
            dst.append(list(row))
    nwb.save(out)
    report = {"output": out, "rows_in": len(rows), "rows_out": len(cleaned)}
    report.update(stats)
    lines = ["清洗完成：%s" % out,
             "  行数 %d → %d；去空格 %d 处，文本转数字 %d 处，转日期 %d 处" % (len(rows), len(cleaned), stats["trimmed_cells"], stats["numbers_converted"], stats["dates_converted"]),
             "  删除空行 %d，重复行 %d" % (stats["empty_rows_removed"], stats["duplicate_rows_removed"])]
    emit(report, args.json, lines)
    return 0


# ---------- analyze ----------

def cmd_analyze(args):
    wb = load_workbook(args.file, data_only=True)
    ws = pick_sheet(wb, args.sheet)
    headers, rows, _ = read_table(ws)
    for col in (args.group_by, args.sum):
        if col not in headers:
            raise SystemExit("错误：列「%s」不存在，可选列：%s" % (col, headers))
    agg = OrderedDict()
    skipped = 0
    for r in rows:
        g = r.get(args.group_by)
        g = "（空）" if g in (None, "") else str(g)
        num = parse_number(r.get(args.sum))
        if num is None:
            skipped += 1
            continue
        slot = agg.setdefault(g, {"count": 0, "sum": 0.0, "min": None, "max": None})
        slot["count"] += 1
        slot["sum"] += num
        slot["min"] = num if slot["min"] is None else min(slot["min"], num)
        slot["max"] = num if slot["max"] is None else max(slot["max"], num)
    result = []
    total = sum(v["sum"] for v in agg.values())
    for g, v in sorted(agg.items(), key=lambda kv: -kv[1]["sum"]):
        result.append({"group": g, "count": v["count"], "sum": round(v["sum"], 2),
                       "avg": round(v["sum"] / v["count"], 2),
                       "share": round(v["sum"] / total, 4) if total else 0,
                       "min": v["min"], "max": v["max"]})
    if args.top:
        result = result[:args.top]
    report = {"group_by": args.group_by, "sum_column": args.sum,
              "total": round(total, 2), "skipped_non_numeric": skipped, "groups": result}
    lines = ["按「%s」汇总「%s」（总计 %s，跳过非数字 %d 行）" % (args.group_by, args.sum, format(total, ",.2f"), skipped)]
    for g in result:
        lines.append("  %s：%d 条，合计 %s，均值 %s，占比 %.1f%%" % (g["group"], g["count"], format(g["sum"], ",.2f"), format(g["avg"], ",.2f"), g["share"] * 100))
    emit(report, args.json, lines)
    return 0
# ---------- build ----------

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(name="Microsoft YaHei", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Microsoft YaHei", bold=True, size=14, color="1F4E79")
BAND_FILL = PatternFill("solid", fgColor="DDEBF7")
THIN = Side(style="thin", color="B4C6E7")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
TOTAL_BORDER = Border(left=THIN, right=THIN, top=Side(style="medium", color="1F4E79"), bottom=THIN)


def guess_format(values):
    nums = [v for v in values if isinstance(v, (int, float))]
    if nums and len(nums) >= max(1, len(values) * 0.7):
        return "#,##0.00" if any(isinstance(v, float) and v % 1 for v in nums) else "#,##0"
    dates = [v for v in values if isinstance(v, (date, datetime))]
    if dates and len(dates) >= max(1, len(values) * 0.7):
        return "yyyy-mm-dd"
    return None


def write_table(ws, headers, rows, title=None, sum_columns=(), group_by=None, chart=None):
    start = 1
    if title:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(len(headers), 1))
        c = ws.cell(row=1, column=1, value=title)
        c.font = TITLE_FONT
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 26
        start = 2
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start, column=j, value=h)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    formats = {}
    for h in headers:
        formats[h] = guess_format([r.get(h) for r in rows])
    for i, r in enumerate(rows):
        row_no = start + 1 + i
        for j, h in enumerate(headers, 1):
            v = r.get(h)
            c = ws.cell(row=row_no, column=j, value=v)
            c.border = BORDER
            c.font = Font(name="Microsoft YaHei", size=11)
            if i % 2 == 1:
                c.fill = BAND_FILL
            if formats[h]:
                c.number_format = formats[h]
            if isinstance(v, (int, float)):
                c.alignment = Alignment(horizontal="right")
            elif isinstance(v, (date, datetime)):
                c.alignment = Alignment(horizontal="center")
    last_data = start + len(rows)
    total_row = None
    if sum_columns:
        total_row = last_data + 1
        ws.cell(row=total_row, column=1, value="合计").font = Font(name="Microsoft YaHei", bold=True, size=11)
        for j, h in enumerate(headers, 1):
            c = ws.cell(row=total_row, column=j)
            c.border = TOTAL_BORDER
            c.font = Font(name="Microsoft YaHei", bold=True, size=11)
            if h in sum_columns:
                col = get_column_letter(j)
                c.value = "=SUM(%s%d:%s%d)" % (col, start + 1, col, last_data)
                c.number_format = formats[h] or "#,##0.00"
                c.alignment = Alignment(horizontal="right")
    for j, h in enumerate(headers, 1):
        width = max([display_width(h)] + [display_width(r.get(h)) for r in rows])
        ws.column_dimensions[get_column_letter(j)].width = min(max(width + 2, 10), 40)
    ws.freeze_panes = ws.cell(row=start + 1, column=1).coordinate
    if rows:
        ws.auto_filter.ref = "A%d:%s%d" % (start, get_column_letter(len(headers)), last_data)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = "landscape" if len(headers) > 6 else "portrait"
    ws.print_title_rows = "%d:%d" % (start, start)
    ws.oddFooter.center.text = "第 &P 页 / 共 &N 页"
    if group_by and sum_columns and group_by in headers:
        gcol = headers.index(group_by) + 1
        scol_name = sum_columns[0]
        scol = headers.index(scol_name) + 1
        groups = []
        for r in rows:
            g = r.get(group_by)
            g = "（空）" if g in (None, "") else str(g)
            if g not in groups:
                groups.append(g)
        srow = (total_row or last_data) + 2
        ws.cell(row=srow, column=1, value="按「%s」汇总" % group_by).font = Font(name="Microsoft YaHei", bold=True, size=12, color="1F4E79")
        for j, h in enumerate([group_by, "条数", scol_name + "合计", "占比"], 1):
            c = ws.cell(row=srow + 1, column=j, value=h)
            c.font = HEADER_FONT
            c.fill = HEADER_FILL
            c.alignment = Alignment(horizontal="center")
            c.border = BORDER
        gletter, sletter = get_column_letter(gcol), get_column_letter(scol)
        for i, g in enumerate(groups):
            rn = srow + 2 + i
            ws.cell(row=rn, column=1, value=g).border = BORDER
            c2 = ws.cell(row=rn, column=2, value="=COUNTIF($%s$%d:$%s$%d,A%d)" % (gletter, start + 1, gletter, last_data, rn))
            c3 = ws.cell(row=rn, column=3, value="=SUMIF($%s$%d:$%s$%d,A%d,$%s$%d:$%s$%d)" % (gletter, start + 1, gletter, last_data, rn, sletter, start + 1, sletter, last_data))
            c4 = ws.cell(row=rn, column=4, value="=IF(SUM($C$%d:$C$%d)=0,0,C%d/SUM($C$%d:$C$%d))" % (srow + 2, srow + 1 + len(groups), rn, srow + 2, srow + 1 + len(groups)))
            for c in (c2, c3, c4):
                c.border = BORDER
                c.alignment = Alignment(horizontal="right")
            c3.number_format = "#,##0.00"
            c4.number_format = "0.0%"
        if chart:
            ch = {"bar": BarChart, "line": LineChart, "pie": PieChart}[chart]()
            ch.title = "%s（按%s）" % (scol_name, group_by)
            ch.style = 10
            data = Reference(ws, min_col=3, min_row=srow + 1, max_row=srow + 1 + len(groups))
            cats = Reference(ws, min_col=1, min_row=srow + 2, max_row=srow + 1 + len(groups))
            ch.add_data(data, titles_from_data=True)
            ch.set_categories(cats)
            ch.height, ch.width = 7.5, 14
            ws.add_chart(ch, "F%d" % srow)
    return {"header_row": start, "last_data_row": last_data, "total_row": total_row}


def read_csv_rows(path):
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        headers = reader.fieldnames or []
        rows = []
        for raw in reader:
            row = {}
            for h in headers:
                v = raw.get(h)
                if v in (None, ""):
                    row[h] = None
                    continue
                num = parse_number(v)
                d = parse_date(v)
                row[h] = num if num is not None else (d if d is not None else v.strip())
            rows.append(row)
    return headers, rows


def cmd_build(args):
    headers, rows = read_csv_rows(args.csv)
    if not headers:
        raise SystemExit("错误：CSV 没有表头")
    if args.sum:
        sum_columns = [args.sum]
    else:
        sum_columns = []
        for h in headers:
            vals = [r.get(h) for r in rows]
            if vals and any(isinstance(v, (int, float)) for v in vals) and all(isinstance(v, (int, float)) or v is None for v in vals):
                sum_columns.append(h)
    wb = Workbook()
    ws = wb.active
    ws.title = args.sheet_name
    meta = write_table(ws, headers, rows, title=args.title, sum_columns=sum_columns,
                       group_by=args.group_by, chart=args.chart)
    out = args.output or str(Path(args.csv).with_suffix(".xlsx"))
    wb.save(out)
    report = {"output": out, "rows": len(rows), "columns": headers, "sum_columns": sum_columns}
    report.update(meta)
    lines = ["报表已生成：%s" % out, "  %d 行数据，列：%s" % (len(rows), "、".join(headers)),
             "  合计公式列：%s" % (sum_columns or "无")]
    emit(report, args.json, lines)
    return 0
# ---------- audit ----------

def formula_pattern(formula):
    return re.sub(r"(\$?[A-Z]{1,3})\$?\d+", r"\1#", str(formula))


def cmd_audit(args):
    wb = load_workbook(args.file, data_only=False)
    findings = []
    formula_count = 0
    for name in wb.sheetnames:
        ws = wb[name]
        col_patterns = {}
        for row in ws.iter_rows():
            for c in row:
                if c.data_type != "f":
                    continue
                formula_count += 1
                v = str(c.value or "")
                if any(e in v for e in ("#REF!", "#VALUE!", "#NAME?", "#DIV/0!", "#N/A")):
                    findings.append({"sheet": name, "cell": c.coordinate,
                                     "issue": "公式含错误标记", "formula": v})
                pat = formula_pattern(v)
                col_patterns.setdefault(c.column_letter, Counter())[pat] += 1
        for col, counter in col_patterns.items():
            if len(counter) <= 1:
                continue
            col_idx = ws[col + "1"].column
            cells = [c for row in ws.iter_rows(min_col=col_idx, max_col=col_idx)
                     for c in row if c.data_type == "f"]
            cells.sort(key=lambda c: c.row)
            # 只在连续行块内比较：合计行、汇总表等独立区块不算不一致
            blocks, block = [], []
            for c in cells:
                if block and c.row != block[-1].row + 1:
                    blocks.append(block); block = []
                block.append(c)
            if block:
                blocks.append(block)
            for block in blocks:
                if len(block) < 3:
                    continue
                pats = Counter(formula_pattern(c.value) for c in block)
                if len(pats) <= 1:
                    continue
                common = pats.most_common(1)[0][0]
                for c in block:
                    if formula_pattern(c.value) != common:
                        findings.append({"sheet": name, "cell": c.coordinate,
                                         "issue": "连续行内公式模式不一致（主流模式 %s）" % common,
                                         "formula": str(c.value)})
    report = {"file": args.file, "formula_cells": formula_count, "findings": findings}
    lines = ["公式审计：共 %d 个公式，发现 %d 处问题" % (formula_count, len(findings))]
    for f in findings:
        lines.append("  [%s] %s：%s — %s" % (f["sheet"], f["cell"], f["issue"], f["formula"]))
    if not findings:
        lines.append("  未发现报错公式或同列不一致的公式。")
    emit(report, args.json, lines)
    return 0


# ---------- convert ----------

def cmd_convert(args):
    if args.to == "csv":
        wb = load_workbook(args.file, data_only=True)
        outdir = Path(args.outdir or ".")
        outdir.mkdir(parents=True, exist_ok=True)
        made = []
        for name in wb.sheetnames:
            ws = wb[name]
            path = outdir / ("%s_%s.csv" % (Path(args.file).stem, name))
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f)
                for row in ws.iter_rows(values_only=True):
                    w.writerow(["" if v is None else v for v in row])
            made.append(str(path))
        emit({"converted": made}, args.json, ["已导出：%s" % ", ".join(made)])
    else:
        headers, rows = read_csv_rows(args.file)
        wb = Workbook()
        ws = wb.active
        write_table(ws, headers, rows)
        out = args.output or str(Path(args.file).with_suffix(".xlsx"))
        wb.save(out)
        emit({"output": out}, args.json, ["已转换：%s" % out])
    return 0


# ---------- demo ----------

DEMO_ROWS = [
    ("华东", "王小明", "办公椅", 12, 459.0), ("华东", "李娜", "显示器", 5, 1299.0),
    ("华北", "张伟", "办公椅", 8, 459.0), ("华南", "陈静", "键盘", 20, 199.0),
    ("华东", "王小明", "键盘", 15, 199.0), ("华北", "刘洋", "显示器", 3, 1299.0),
    ("华南", "陈静", "办公椅", 6, 459.0), ("华北", "张伟", "鼠标", 25, 89.0),
]


def cmd_demo(args):
    headers = ["地区", "销售员", "产品", "数量", "单价", "金额"]
    rows = []
    for region, seller, product, qty, price in DEMO_ROWS:
        rows.append({"地区": region, "销售员": seller, "产品": product,
                     "数量": qty, "单价": price, "金额": round(qty * price, 2)})
    wb = Workbook()
    ws = wb.active
    ws.title = "销售明细"
    write_table(ws, headers, rows, title="演示报表 · 销售汇总", sum_columns=["金额"],
                group_by="地区", chart="bar")
    out = args.output or "demo.xlsx"
    wb.save(out)
    wb2 = load_workbook(out)
    ws2 = wb2["销售明细"]
    total_cell = None
    for row in ws2.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("=SUM("):
                total_cell = c.coordinate
    checks = {"file_saved": Path(out).exists(), "sum_formula_found": total_cell,
              "chart_count": len(ws2._charts), "sheets": wb2.sheetnames}
    ok = bool(checks["file_saved"] and total_cell and checks["chart_count"] >= 1)
    lines = ["演示报表：%s" % out,
             "  自检：合计公式在 %s，图表 %d 个 → %s" % (total_cell, checks["chart_count"], "通过" if ok else "未通过")]
    emit({"output": out, "checks": checks, "ok": ok}, args.json, lines)
    return 0 if ok else 1


# ---------- 入口 ----------

def main(argv=None):
    p = argparse.ArgumentParser(description="Excel 电子表格工作台（xlsx-workbench）")
    sub = p.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("inspect", help="体检工作簿")
    s.add_argument("file"); s.add_argument("--sheet"); s.add_argument("--json", action="store_true")
    s.set_defaults(fn=cmd_inspect)
    s = sub.add_parser("clean", help="清洗数据")
    s.add_argument("file"); s.add_argument("-o", "--output"); s.add_argument("--sheet")
    s.add_argument("--dedupe", action="store_true"); s.add_argument("--json", action="store_true")
    s.set_defaults(fn=cmd_clean)
    s = sub.add_parser("analyze", help="按分类汇总")
    s.add_argument("file"); s.add_argument("--group-by", required=True); s.add_argument("--sum", required=True)
    s.add_argument("--sheet"); s.add_argument("--top", type=int); s.add_argument("--json", action="store_true")
    s.set_defaults(fn=cmd_analyze)
    s = sub.add_parser("build", help="从 CSV 生成报表")
    s.add_argument("csv"); s.add_argument("-o", "--output"); s.add_argument("--title")
    s.add_argument("--group-by"); s.add_argument("--sum"); s.add_argument("--sheet-name", default="数据")
    s.add_argument("--chart", choices=["bar", "line", "pie"]); s.add_argument("--json", action="store_true")
    s.set_defaults(fn=cmd_build)
    s = sub.add_parser("audit", help="公式审计")
    s.add_argument("file"); s.add_argument("--json", action="store_true")
    s.set_defaults(fn=cmd_audit)
    s = sub.add_parser("convert", help="xlsx 与 csv 互转")
    s.add_argument("file"); s.add_argument("--to", choices=["csv", "xlsx"], required=True)
    s.add_argument("-o", "--output"); s.add_argument("--outdir"); s.add_argument("--json", action="store_true")
    s.set_defaults(fn=cmd_convert)
    s = sub.add_parser("demo", help="生成演示报表并自检")
    s.add_argument("-o", "--output"); s.add_argument("--json", action="store_true")
    s.set_defaults(fn=cmd_demo)
    args = p.parse_args(argv)
    return args.fn(args)


if __name__ == "__main__":
    sys.exit(main())
