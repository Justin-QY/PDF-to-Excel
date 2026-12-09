# -*- coding: utf-8 -*-
"""
PDF 表格 → Excel 转换核心（通用表格 + 天天采配专用模板）

自动完成：
  1. 基于矩形网格 + 文字坐标重建表格（不依赖 pdf 表格识别，页尾行不会丢）
  2. 跨页断裂行自动合并（品名等长文本被翻页截断时自动拼接）
  3. 多区块自动识别（中农/含费价 11 列区块、品牌价 9 列区块）
  4. 每份源表输出到独立工作表，保留原列数与原序号
  5. 套用《欢迎访问天天采配》模板的完整单元格样式
"""

import os
import re
from collections import Counter

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break

from generic_tables import GenericTableError, extract_pages

# ============================ 模板样式（克隆参考文件） ============================
HEADERS = ["序号", "编码", "品名", "规格", "产地", "单位", "采价地点",
           "中农参考价", "中农浮动参考价", "含费参考价", "含费浮动参考价",
           "品牌参考价", "品牌浮动参考价"]
COL_WIDTHS = {"A": 8, "B": 10, "C": 40, "D": 30, "E": 23, "F": 8, "G": 40,
              "H": 13, "I": 17, "J": 13, "K": 17, "L": 13, "M": 17}

F_TITLE = Font(name="微软雅黑", size=16, bold=True, color="FFFFFFFF")
F_META = Font(name="微软雅黑", size=10, color="FF000000")
F_HEAD = Font(name="微软雅黑", size=11, bold=True, color="FFFFFFFF")
F_DATA = Font(name="Calibri", size=11, color="FF000000")
FILL_TITLE = PatternFill(fill_type="solid", fgColor="FF17365D")
FILL_HEAD = PatternFill(fill_type="solid", fgColor="FF5B9BD5")
BORDER_HEAD = Border(bottom=Side(style="thin", color="FFBFBFBF"))
A_TITLE = Alignment(horizontal="center", vertical="center")
A_META_L = Alignment(horizontal="left", vertical="center")
A_META_R = Alignment(horizontal="right", vertical="center")
A_META_W = Alignment(horizontal="left", vertical="center", wrap_text=True)
A_HEAD = Alignment(horizontal="center", vertical="center", wrap_text=True)
A_CENTER = Alignment(horizontal="center", vertical="center")
A_LEFT = Alignment(horizontal="left", vertical="center")
A_RIGHT = Alignment(horizontal="right", vertical="center")

PUBLIC_COLS = 7                     # 前 7 列（序号~采价地点）为各区块公共列
SUPPORTED_TABLE_COLS = {11, 9}
OUTPUT_MODE = "single"              # "single" or "separate"
PARSER_MODES = {"auto", "tiantian", "generic"}
TABLE_STRATEGIES = {"auto", "lines", "text"}
PLACEHOLDER = ("", "？", "?", "-", "—", "/", "\\")


class ConvertError(Exception):
    pass


# ============================ 网格提取 ============================
def _cluster(items, tol=2.0):
    """把 [(值, 权重)] 按容差聚成 [(中心, 总权重)]"""
    if not items:
        return []
    items = sorted(items)
    groups, cur = [], [items[0]]
    for it in items[1:]:
        if it[0] - cur[-1][0] <= tol:
            cur.append(it)
        else:
            groups.append(cur)
            cur = [it]
    groups.append(cur)
    out = []
    for g in groups:
        w = sum(x[1] for x in g)
        out.append((round(sum(x[0] * x[1] for x in g) / w, 1), w))
    return out


def _grid(pg):
    cx, cy = Counter(), Counter()
    for r in pg.rects:
        cx[round(r["x0"], 1)] += 1
        cx[round(r["x1"], 1)] += 1
        cy[round(r["top"], 1)] += 1
        cy[round(r["bottom"], 1)] += 1
    xs = _cluster([(float(k), v) for k, v in cx.items() if v >= 2])
    ys = _cluster([(float(k), v) for k, v in cy.items() if v >= 2])
    return xs, ys


def _pick(lines, ratio=0.45, minw=2):
    """保留贯穿足够多行的边界线"""
    if not lines:
        return []
    mx = max(w for _, w in lines)
    th = max(minw, mx * ratio)
    return [c for c, w in lines if w >= th]


def extract_records(pdf_path, progress=None, log=None):
    """
    返回 (recs, blocks, header)
      recs   : [{'seq':int, 'page':int, 'cells':{列下标:文本}}]
      blocks : [{'ncol':int,'rows':int,'lo':int,'hi':int,'missing':[...],'p0':int,'p1':int}]
      header : {'title','print_date','table_no','note','ref_month'}
    """
    log = log or (lambda *_: None)
    recs = []
    table_signature = None
    table_id = 0
    try:
        pdf = pdfplumber.open(pdf_path)
    except Exception as e:
        raise ConvertError(f"无法打开 PDF：{e}")

    with pdf:
        total = len(pdf.pages)
        header = {"title": "", "print_date": "", "table_no": "", "note": "", "ref_month": ""}
        for pi in range(total):
            if progress:
                progress(pi, total, f"解析第 {pi+1}/{total} 页")
            pg = pdf.pages[pi]

            if pi == 0:
                header = _parse_header(pg.extract_text() or "")

            xs_c, ys_c = _grid(pg)
            xs = sorted(_pick(xs_c, 0.45))
            ys = sorted(_pick(ys_c, 0.45))
            # 列边界不足 6 条时，沿用上一页的列定义
            if len(xs) < 6 or len(ys) < 2:
                continue

            cols = list(zip(xs[:-1], xs[1:]))
            rows = list(zip(ys[:-1], ys[1:])) + [(ys[-1], 1e9)]

            cells = {}
            for w in pg.extract_words():
                xm = (w["x0"] + w["x1"]) / 2
                ym = (w["top"] + w["bottom"]) / 2
                ci = next((i for i, (a, b) in enumerate(cols) if a <= xm < b), None)
                if ci is None:
                    if xm < xs[0]:
                        ci = 0
                    else:
                        continue
                ri = next((i for i, (a, b) in enumerate(rows) if a <= ym < b), None)
                if ri is None:
                    continue
                cells.setdefault((ri, ci), []).append(w)

            for ri in sorted({r for r, _ in cells}):
                rowtxt = {}
                for (r, c), wl in cells.items():
                    if r != ri:
                        continue
                    wl.sort(key=lambda w: (round(w["top"]), w["x0"]))
                    rowtxt[c] = "".join(w["text"] for w in wl)
                full = "".join(rowtxt.values())
                if "价格说明" in full or "序号" in full:
                    if "序号" in full:
                        signature = tuple((c, re.sub(r"\s+", "", t))
                                          for c, t in sorted(rowtxt.items()) if t.strip())
                        if table_signature is not None and signature != table_signature:
                            table_id += 1
                        table_signature = signature
                    continue                                 # 页眉/表头区
                seq = rowtxt.get(0, "").strip()
                if re.fullmatch(r"\d+", seq):
                    recs.append({"seq": int(seq), "page": pi + 1,
                                 "table_id": table_id, "cells": dict(rowtxt)})
                elif recs:
                    for c, t in rowtxt.items():              # 续行 → 追加到上一条
                        if c == 0 and re.fullmatch(r"\d+", t.strip()):
                            continue
                        recs[-1]["cells"][c] = recs[-1]["cells"].get(c, "") + t

    if not recs:
        raise ConvertError("未能从该 PDF 中提取到清单数据，请确认文件格式。")

    blocks = _split_blocks(recs)
    return recs, blocks, header


def _split_blocks(recs):
    """按表头变化或序号回退切分区块，并统计完整性问题"""
    raw, cur = [], []
    for r in recs:
        if cur and (r.get("table_id", 0) != cur[-1].get("table_id", 0)
                    or r["seq"] <= cur[-1]["seq"]):
            raw.append(cur)
            cur = []
        cur.append(r)
    if cur:
        raw.append(cur)

    blocks = []
    for b in raw:
        seqs = [r["seq"] for r in b]
        ncol = max(max(int(k) for k in r["cells"]) for r in b) + 1
        blocks.append({
            "ncol": ncol,
            "rows": len(b),
            "lo": min(seqs),
            "hi": max(seqs),
            "missing": sorted(set(range(min(seqs), max(seqs) + 1)) - set(seqs)),
            "p0": b[0]["page"],
            "p1": b[-1]["page"],
        })
    return blocks


def _parse_header(text):
    """从首页文本解析标题 / 打印日期 / 表号 / 价格说明 / 参考月"""
    lines = [l.strip() for l in text.split("\n") if l.strip()]
    h = {"title": "", "print_date": "", "table_no": "", "note": "", "ref_month": ""}
    if lines:
        h["title"] = re.sub(r"-{2,}", "—", lines[0]).strip()

    for i, l in enumerate(lines):
        m = re.search(r"打印日期[：:]\s*([0-9\-/.年月日]+)", l)
        if m and not h["print_date"]:
            h["print_date"] = m.group(1).strip()
        m = re.search(r"表号[：:]\s*(\S+)", l)
        if m and not h["table_no"]:
            h["table_no"] = m.group(1).strip()
        if "价格说明" in l and not h["note"]:
            note = l
            j = i
            while "。" not in note and j + 1 < len(lines):
                j += 1
                note += lines[j]
            h["note"] = re.sub(r"\s+", "", note)
    m = re.search(r"(\d{4})年(\d{1,2})月", h["note"])
    if m:
        h["ref_month"] = f"{m.group(1)}年{int(m.group(2)):02d}月"
    return h


# ============================ 数据规整 ============================
def _clean_text(v):
    """文本列：仅去首尾空白；「？」表示原文档占位，按模板保留"""
    if v is None:
        return None
    s = str(v).strip()
    return s or None


def _clean_price(v):
    if v is None:
        return None
    s = str(v).strip()
    if s in PLACEHOLDER:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def compose_rows(recs, blocks):
    """按每个源表的原始列布局生成行数据，并保留源序号"""
    view = []
    pos = 0
    for bi, meta in enumerate(blocks):
        nc = meta["ncol"]
        if nc not in SUPPORTED_TABLE_COLS:
            raise ConvertError(f"发现未知的表结构（{nc} 列），无法确定价格列位置。")
        for r in recs[pos: pos + meta["rows"]]:
            c = r["cells"]
            out = [None] * nc
            out[0] = r["seq"]
            for i in range(1, PUBLIC_COLS):
                out[i] = _clean_text(c.get(i))
            for i in range(nc - PUBLIC_COLS):
                out[PUBLIC_COLS + i] = _clean_price(c.get(PUBLIC_COLS + i))
            view.append((r["seq"], r["page"], out, bi, nc))
        pos += meta["rows"]

    return view


# ============================ 生成 Excel ============================
def _table_headers(nc):
    if nc == 11:
        return HEADERS[:11]
    if nc == 9:
        return HEADERS[:7] + HEADERS[11:13]
    raise ConvertError(f"发现未知的表结构（{nc} 列），无法生成表头。")


def _build_workbook_separate_sheets(view, header, out_path, sheet_name="商品清单"):
    wb = Workbook()
    title = header.get("title") or "商品清单采购清单"
    blocks = {}
    for item in view:
        blocks.setdefault(item[3], []).append(item)

    sheet_counts = Counter()
    max_row = 0
    for bi, items in blocks.items():
        nc = items[0][4]
        if nc == 11:
            base_name = "中农含费价"
        elif nc == 9:
            base_name = "品牌价"
        else:
            raise ConvertError(f"发现未知的表结构（{nc} 列），无法生成工作表。")
        headers = _table_headers(nc)

        sheet_counts[base_name] += 1
        suffix = sheet_counts[base_name]
        name = base_name if suffix == 1 else f"{base_name}{suffix}"
        ws = wb.active if bi == next(iter(blocks)) else wb.create_sheet()
        ws.title = name if sheet_name == "商品清单" else f"{sheet_name}{suffix}"

        ws.cell(1, 1, title)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=nc)
        c = ws.cell(1, 1)
        c.font, c.fill, c.alignment = F_TITLE, FILL_TITLE, A_TITLE
        ws.row_dimensions[1].height = 30

        ws.cell(2, 1, f"打印日期：{header.get('print_date','')}".rstrip("："))
        ws.cell(2, 1).font = F_META
        ws.cell(2, 1).alignment = A_META_L
        ws.cell(2, nc, f"表号：{header.get('table_no','')}".rstrip("："))
        ws.cell(2, nc).font = F_META
        ws.cell(2, nc).alignment = A_META_R
        ws.row_dimensions[2].height = 20

        ws.cell(3, 1, header.get("note") or "")
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=nc)
        c = ws.cell(3, 1)
        c.font, c.alignment = F_META, A_META_W
        ws.row_dimensions[3].height = 30

        for i, h in enumerate(headers, start=1):
            cell = ws.cell(4, i, h)
            cell.font, cell.fill = F_HEAD, FILL_HEAD
            cell.alignment, cell.border = A_HEAD, BORDER_HEAD
        ws.row_dimensions[4].height = 28

        for row_idx, (_seq, _page, row, _block_no, _nc) in enumerate(items, start=5):
            cell = ws.cell(row_idx, 1, row[0])
            cell.font, cell.alignment = F_DATA, A_CENTER
            cell = ws.cell(row_idx, 2, row[1])
            cell.font, cell.alignment, cell.number_format = F_DATA, A_LEFT, "@"
            for col in range(3, 8):
                cell = ws.cell(row_idx, col, row[col - 1])
                cell.font, cell.alignment = F_DATA, A_LEFT
            for col in range(8, nc + 1):
                cell = ws.cell(row_idx, col, row[col - 1])
                cell.font, cell.alignment, cell.number_format = F_DATA, A_RIGHT, "0.00"

        for col in range(1, nc + 1):
            key = chr(64 + col)
            ws.column_dimensions[key].width = COL_WIDTHS[key]
        ws.freeze_panes = "A5"
        ws.sheet_view.showGridLines = False
        max_row = max(max_row, 4 + len(items))

    if not blocks:
        ws = wb.active
        ws.title = sheet_name
    wb.properties.title = sheet_name
    wb.save(out_path)
    return max_row


def _build_workbook_single_sheet(view, header, out_path, sheet_name="商品清单"):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    max_cols = max((item[4] for item in view), default=11)

    title = header.get("title") or "商品清单采购清单"
    ws.cell(1, 1, title)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_cols)
    c = ws.cell(1, 1)
    c.font, c.fill, c.alignment = F_TITLE, FILL_TITLE, A_TITLE
    ws.row_dimensions[1].height = 30

    ws.cell(2, 1, f"打印日期：{header.get('print_date','')}".rstrip("："))
    ws.cell(2, 1).font, ws.cell(2, 1).alignment = F_META, A_META_L
    ws.cell(2, max_cols, f"表号：{header.get('table_no','')}".rstrip("："))
    ws.cell(2, max_cols).font, ws.cell(2, max_cols).alignment = F_META, A_META_R
    ws.row_dimensions[2].height = 20

    note = header.get("note") or ""
    ws.cell(3, 1, note)
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=max_cols)
    c = ws.cell(3, 1)
    c.font, c.alignment = F_META, A_META_W
    ws.row_dimensions[3].height = 30

    grouped = {}
    for item in view:
        grouped.setdefault(item[3], []).append(item)

    row_cursor = 4
    for block_index, items in grouped.items():
        nc = items[0][4]
        if block_index:
            ws.cell(row_cursor, 1, note)
            ws.merge_cells(start_row=row_cursor, start_column=1,
                           end_row=row_cursor, end_column=nc)
            c = ws.cell(row_cursor, 1)
            c.font, c.alignment = F_META, A_META_W
            ws.row_dimensions[row_cursor].height = 24
            row_cursor += 1

        for col, label in enumerate(_table_headers(nc), start=1):
            cell = ws.cell(row_cursor, col, label)
            cell.font, cell.fill = F_HEAD, FILL_HEAD
            cell.alignment, cell.border = A_HEAD, BORDER_HEAD
        ws.row_dimensions[row_cursor].height = 28
        row_cursor += 1

        for _seq, _page, row, _block_no, _nc in items:
            cell = ws.cell(row_cursor, 1, row[0])
            cell.font, cell.alignment = F_DATA, A_CENTER
            cell = ws.cell(row_cursor, 2, row[1])
            cell.font, cell.alignment, cell.number_format = F_DATA, A_LEFT, "@"
            for col in range(3, 8):
                cell = ws.cell(row_cursor, col, row[col - 1])
                cell.font, cell.alignment = F_DATA, A_LEFT
            for col in range(8, nc + 1):
                cell = ws.cell(row_cursor, col, row[col - 1])
                cell.font, cell.alignment, cell.number_format = F_DATA, A_RIGHT, "0.00"
            row_cursor += 1

    for col in range(1, max_cols + 1):
        key = chr(64 + col)
        ws.column_dimensions[key].width = COL_WIDTHS[key]
    # 单工作表模式下多段表格共用一张表，冻结表头只对第一段有效，
    # 滚动到后面几段时表头会对不上，所以这里不冻结。
    ws.sheet_view.showGridLines = False
    wb.properties.title = sheet_name
    wb.save(out_path)
    return row_cursor - 1


def build_workbook(view, header, out_path, sheet_name="商品清单", layout_mode=None):
    mode = layout_mode or OUTPUT_MODE
    if mode == "single":
        return _build_workbook_single_sheet(view, header, out_path, sheet_name)
    if mode == "separate":
        return _build_workbook_separate_sheets(view, header, out_path, sheet_name)
    raise ConvertError(f"未知的输出方式：{mode}")


# ============================ 文件名 ============================
def guess_output_name(pdf_path, header=None):
    """导出文件名 = 导入文件名（仅把扩展名改为 .xlsx）

    例：欢迎访问天天采配--参考7月数据_2026年8月执行.pdf
        → 欢迎访问天天采配--参考7月数据_2026年8月执行.xlsx
    """
    base = os.path.splitext(os.path.basename(pdf_path))[0]
    return base + ".xlsx"


# ============================ 对外主入口 ============================
def _convert_tiantian(pdf_path, out_dir, progress, log, layout_mode):
    """原有专用模板转换，保持价格类型、断行修复和排版行为。"""
    recs, blocks, header = extract_records(pdf_path, progress, log)

    for bi, b in enumerate(blocks, 1):
        note = "序号完整" if not b["missing"] else f"缺号 {b['missing']}"
        log(f"  区块{bi}：{b['ncol']} 列 / {b['rows']} 行 / 序号 {b['lo']}-{b['hi']} / {note}")

    view = compose_rows(recs, blocks)
    out_name = guess_output_name(pdf_path, header)
    out_path = os.path.join(out_dir, out_name)
    mode = layout_mode or OUTPUT_MODE
    build_workbook(view, header, out_path, layout_mode=mode)

    log(f"  已导出：{out_name}（数据 {len(view)} 行）")
    return {
        "pdf": pdf_path,
        "output": out_path,
        "rows": len(view),
        "blocks": blocks,
        "header": header,
        "layout_mode": mode,
        "parser_mode": "tiantian",
        "warnings": [f"区块{i+1} 序号缺号 {b['missing']}" for i, b in enumerate(blocks) if b["missing"]],
    }


def _matches_tiantian(pdf_path, progress=None):
    """保守选择旧模板：每个非空页均需匹配字段及矩形列网格。

    仅有 9 / 11 列或标题里出现天天采配都不够；混合其他格式的文件
    走通用解析，以免旧解析器跳过页面或把其他字段当价格清空。
    """
    try:
        with pdfplumber.open(pdf_path) as pdf:
            found = False
            for i, page in enumerate(pdf.pages):
                if progress:
                    progress(i, max(len(pdf.pages), 1), f"检查模板第 {i + 1}/{len(pdf.pages)} 页")
                # Mixed image/text documents must take the path that reports
                # possible unconverted scan regions, rather than skip them silently.
                if any((im["x1"] - im["x0"]) * (im["bottom"] - im["top"])
                       > page.width * page.height * 0.1 for im in page.images):
                    return False
                words = page.extract_words()
                if not words:
                    return False
                xs_c, ys_c = _grid(page)
                xs, ys = sorted(_pick(xs_c)), sorted(_pick(ys_c))
                nc = len(xs) - 1
                if nc not in SUPPORTED_TABLE_COLS or len(ys) < 2:
                    return False
                cols, rows = list(zip(xs[:-1], xs[1:])), list(zip(ys[:-1], ys[1:]))
                cells = {}
                for word in words:
                    xm, ym = (word["x0"] + word["x1"]) / 2, (word["top"] + word["bottom"]) / 2
                    ci = next((j for j, (lo, hi) in enumerate(cols) if lo <= xm < hi), None)
                    ri = next((j for j, (lo, hi) in enumerate(rows) if lo <= ym < hi), None)
                    if ci is not None and ri is not None:
                        cells.setdefault((ri, ci), []).append(word)
                expected = _table_headers(nc)
                matched = False
                for ri in sorted({r for r, _ in cells}):
                    values = []
                    for ci in range(nc):
                        ordered = sorted(cells.get((ri, ci), []),
                                         key=lambda w: (round(w["top"]), w["x0"]))
                        values.append(re.sub(r"\s+", "", "".join(w["text"] for w in ordered)))
                    if "序号" in values and values != expected:
                        return False
                    matched = matched or values == expected
                if not matched:
                    return False
                found = True
                page.close()
            return found
    except Exception:
        # The actual parser reports unreadable/encrypted PDF errors consistently.
        return False


def _layout_positions(values, tolerance=0.35):
    """Collapse PDF coordinates only when they represent the same visual edge."""
    positions = []
    for value in sorted(float(value) for value in values):
        if not positions or value - positions[-1] > tolerance:
            positions.append(value)
    if len(positions) < 2:
        positions.append(positions[0] + 1 if positions else 1)
    return positions


def _layout_index(positions, value):
    return min(range(len(positions)), key=lambda index: abs(positions[index] - value))


def _page_positions(page):
    xs, ys = [], []
    for table in page["tables"]:
        xs.extend(table.get("col_edges", []))
        ys.extend(table.get("row_edges", []))
        for row in table.get("boxes", []):
            for box in row:
                if box:
                    xs.extend((box[0], box[2]))
                    ys.extend((box[1], box[3]))
    table_x = [value for table in page["tables"]
               for value in table.get("col_edges", [])]
    table_left = min(table_x) if table_x else None
    table_right = max(table_x) if table_x else None

    def add_outside_x(value):
        if (table_left is None or value < table_left - 0.5
                or value > table_right + 0.5):
            xs.append(value)

    for block in page.get("text_blocks", []):
        x0, top, x1, bottom = block["bbox"]
        ys.extend((top, bottom))
        size = block.get("style", {}).get("size") or 10
        add_outside_x(x0 - size * 0.5)
        add_outside_x(x1 + size * 0.5)
        ys.extend((top - size * 0.12, bottom + size * 0.12))
    for edge in page.get("edges", []):
        add_outside_x(edge["x0"])
        add_outside_x(edge["x1"])
        ys.extend((edge["top"], edge["bottom"]))
    return _layout_positions(xs), _layout_positions(ys)


def _source_font(style):
    raw = (style or {}).get("font") or ""
    leaf = raw.split("+")[-1].casefold()
    if "yahei" in leaf:
        name = "Microsoft YaHei"
    elif "simsun" in leaf or "song" in leaf or "fangsong" in leaf:
        name = "FangSong"
    elif "arial" in leaf:
        name = "Arial"
    elif "helvetica" in leaf:
        name = "Helvetica"
    elif "calibri" in leaf:
        name = "Calibri"
    else:
        name = "Microsoft YaHei"
    size = float((style or {}).get("size") or 10)
    return Font(name=name, size=max(6, min(48, size)),
                bold=bool((style or {}).get("bold")), color="FF000000")


def _layout_alignment(inner, outer, font_size):
    left = max(0, inner[0] - outer[0])
    right = max(0, outer[2] - inner[2])
    top = max(0, inner[1] - outer[1])
    bottom = max(0, outer[3] - inner[3])
    tolerance = max(2.0, font_size * 0.45)
    if abs(left - right) <= tolerance:
        horizontal = "center"
    elif right < left * 0.65:
        horizontal = "right"
    else:
        horizontal = "left"
    if abs(top - bottom) <= tolerance:
        vertical = "center"
    elif bottom < top * 0.65:
        vertical = "bottom"
    else:
        vertical = "top"
    return Alignment(horizontal=horizontal, vertical=vertical, wrap_text=True)


def _ensure_row_capacity(ws, row_start, row_end, font_size):
    required = max(15, font_size * 1.32)
    current = sum(ws.row_dimensions[row].height or 15
                  for row in range(row_start, row_end + 1))
    if current >= required:
        return
    extra = (required - current) / max(1, row_end - row_start + 1)
    for row in range(row_start, row_end + 1):
        ws.row_dimensions[row].height = min(
            409, (ws.row_dimensions[row].height or 15) + extra
        )


def _safe_layout_value(value, page_number, row_index, column_index):
    if value is None:
        return None
    value = str(value)
    if len(value) > 32767 or ILLEGAL_CHARACTERS_RE.search(value):
        raise ConvertError(
            f"第 {page_number} 页表格第 {row_index + 1} 行第 {column_index + 1} 列"
            "包含 Excel 无法保存的过长文本或控制字符，请检查源文件。"
        )
    return value


def _write_layout_text(ws, row_start, row_end, col_start, col_end, value,
                       style, outer_box):
    # OCR boxes can map two adjacent edges to the same sparse layout position.
    # Keep the text in its top-left cell instead of creating an invalid range.
    row_end = max(row_start, row_end)
    col_end = max(col_start, col_end)
    cell = ws.cell(row_start, col_start,
                   _safe_layout_value(value, 0, 0, 0))
    if value is not None:
        cell.data_type = "s"
    cell.number_format = "@"
    cell.font = _source_font(style)
    inner = (style or {}).get("text_bbox") or outer_box
    alignment = _layout_alignment(inner, outer_box,
                                  float((style or {}).get("size") or 10))
    alignment.wrap_text = "\n" in str(value or "")
    cell.alignment = alignment
    if row_end > row_start or col_end > col_start:
        ws.merge_cells(start_row=row_start, start_column=col_start,
                       end_row=row_end, end_column=col_end)
    _ensure_row_capacity(ws, row_start, row_end,
                         float((style or {}).get("size") or 10))
    return cell


def _merge_border_side(border, **sides):
    return Border(left=sides.get("left", border.left),
                  right=sides.get("right", border.right),
                  top=sides.get("top", border.top),
                  bottom=sides.get("bottom", border.bottom))


def _apply_page_edge(ws, edge, xs, ys, row_base):
    style = "medium" if edge["width"] >= 1.1 else "thin"
    color = Side(style=style, color="FF000000")
    if edge["orientation"] == "h":
        boundary = _layout_index(ys, edge["top"])
        col_start = _layout_index(xs, edge["x0"]) + 1
        col_end = _layout_index(xs, edge["x1"])
        row = row_base + boundary - 1 if boundary else row_base
        side_name = "bottom" if boundary else "top"
        for column in range(col_start, col_end + 1):
            cell = ws.cell(row, column)
            setattr(cell, "border",
                    _merge_border_side(cell.border, **{side_name: color}))
    else:
        boundary = _layout_index(xs, edge["x0"])
        row_start = row_base + _layout_index(ys, edge["top"])
        row_end = row_base + _layout_index(ys, edge["bottom"]) - 1
        column = boundary if boundary else 1
        side_name = "right" if boundary else "left"
        for row in range(row_start, row_end + 1):
            cell = ws.cell(row, column)
            setattr(cell, "border",
                    _merge_border_side(cell.border, **{side_name: color}))


def _write_layout_page(ws, page, ys, global_xs, row_base, page_number):
    claimed = []

    def overlaps(row_start, row_end, col_start, col_end):
        return any(not (row_end < top or row_start > bottom
                         or col_end < left or col_start > right)
                   for top, bottom, left, right in claimed)

    for table in page["tables"]:
        if table["ncol"] > 16384:
            raise ConvertError(f"第 {page_number} 页表格超过 Excel 的 16384 列限制。")
        grid = Border(left=Side(style="thin", color="FF000000"),
                      right=Side(style="thin", color="FF000000"),
                      top=Side(style="thin", color="FF000000"),
                      bottom=Side(style="thin", color="FF000000"))
        for row_index, row_boxes in enumerate(table.get("boxes", [])):
            for column_index, box in enumerate(row_boxes):
                if not box:
                    continue
                col_start = _layout_index(global_xs, box[0]) + 1
                col_end = _layout_index(global_xs, box[2])
                row_start = row_base + _layout_index(ys, box[1])
                row_end = row_base + _layout_index(ys, box[3]) - 1
                value = table["rows"][row_index][column_index]
                style = table.get("styles", [])[row_index][column_index]
                cell = _write_layout_text(
                    ws, row_start, row_end, col_start, col_end,
                    _safe_layout_value(value, page_number, row_index, column_index),
                    style, box,
                )
                cell.border = grid
                claimed.append((row_start, row_end, col_start, col_end))

    for block in page.get("text_blocks", []):
        x0, top, x1, bottom = block["bbox"]
        size = float(block.get("style", {}).get("size") or 10)
        start_index = _layout_index(global_xs, x0 - size * 0.5)
        end_index = _layout_index(global_xs, x1 + size * 0.5)
        if start_index:
            start_index -= 1
        if end_index < len(global_xs) - 1:
            end_index += 1
        col_start = start_index + 1
        col_end = end_index
        row_start = row_base + _layout_index(ys, top)
        row_end = row_base + _layout_index(ys, bottom) - 1
        if overlaps(row_start, row_end, col_start, col_end):
            col_start = _layout_index(global_xs, x0) + 1
            col_end = _layout_index(global_xs, x1)
            col_end = max(col_start, col_end)
        if overlaps(row_start, row_end, col_start, col_end):
            continue
        _write_layout_text(ws, row_start, row_end, col_start, col_end,
                           block["text"], block["style"], block["bbox"])
        claimed.append((row_start, row_end, col_start, col_end))

    for edge in page.get("edges", []):
        _apply_page_edge(ws, edge, global_xs, ys, row_base)


def _set_sheet_page_setup(ws, landscape, fit_height=1):
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, fit_height
    ws.page_margins.left = ws.page_margins.right = 0.25
    ws.page_margins.top = ws.page_margins.bottom = 0.35


def _set_column_widths(ws, positions):
    for index, (left, right) in enumerate(zip(positions, positions[1:]), 1):
        pixels = max(1, (right - left) * 96 / 72)
        ws.column_dimensions[get_column_letter(index)].width = max(0.12, (pixels - 5) / 7)


def _set_row_heights(ws, positions, row_base):
    for index, (top, bottom) in enumerate(zip(positions, positions[1:])):
        ws.row_dimensions[row_base + index].height = max(1, min(409, bottom - top))


def _write_generic_workbook(pages, out_path, layout_mode):
    """Rebuild generic PDF pages with their own coordinates, text and rules."""
    wb = Workbook()
    pages = [page for page in pages if page["tables"] or page["text_blocks"]]
    if not pages:
        raise ConvertError("PDF 中没有可输出到 Excel 的内容。")
    page_coordinates = [_page_positions(page) for page in pages]
    all_x = _layout_positions(
        value for page_xs, _ in page_coordinates for value in page_xs
    )
    if len(all_x) - 1 > 16384:
        raise ConvertError("PDF 页面细节超过 Excel 的列数限制，请拆分页面后重试。")

    if layout_mode == "single":
        ws = wb.active
        ws.title = "PDF还原页"
        _set_column_widths(ws, all_x)
        row_cursor = 1
        for index, (page, (page_xs, page_ys)) in enumerate(
                zip(pages, page_coordinates), 1):
            if row_cursor + len(page_ys) - 2 > 1048576:
                raise ConvertError("PDF 内容超过 Excel 的行数限制，请使用多工作表或拆分 PDF。")
            _set_row_heights(ws, page_ys, row_cursor)
            _write_layout_page(ws, page, page_ys, all_x,
                               row_cursor, page["number"])
            if index < len(pages):
                row_cursor += len(page_ys) - 1
                ws.row_dimensions[row_cursor].height = 12
                ws.row_breaks.append(Break(id=row_cursor))
                row_cursor += 1
        _set_sheet_page_setup(ws, pages[0]["width"] >= pages[0]["height"],
                              fit_height=0)
    else:
        used_titles = set()
        first_sheet = True
        for page, (page_xs, page_ys) in zip(pages, page_coordinates):
            base = f"PDF第{page['number']}页"
            title, suffix = base, 2
            while title in used_titles:
                title = f"{base}_{suffix}"
                suffix += 1
            used_titles.add(title)
            ws = wb.active if first_sheet else wb.create_sheet()
            first_sheet = False
            ws.title = title[:31]
            _set_column_widths(ws, page_xs)
            _set_row_heights(ws, page_ys, 1)
            _write_layout_page(ws, page, page_ys, page_xs, 1,
                               page["number"])
            _set_sheet_page_setup(ws, page["width"] >= page["height"])

    wb.properties.title = "PDF 页面还原"
    wb.properties.description = (
        "通用 PDF 按来源页的文字、表格、合并关系、行列尺寸和线条还原；"
        "所有提取值按文本保存，未经自动类型转换。"
    )
    wb.save(out_path)
    return []


def _convert_generic(pdf_path, out_dir, progress, log, layout_mode, table_strategy):
    try:
        pages, tables, warnings = extract_pages(
            pdf_path, strategy=table_strategy, progress=progress, log=log
        )
    except GenericTableError as exc:
        raise ConvertError(str(exc)) from exc
    out_path = os.path.join(out_dir, guess_output_name(pdf_path))
    warnings = list(warnings) + _write_generic_workbook(pages, out_path, layout_mode)
    blocks = [{"ncol": t["ncol"], "rows": len(t["rows"]), "p0": t["page"],
               "p1": t["page"], "strategy": t["strategy"]} for t in tables]
    rows = sum(b["rows"] for b in blocks)
    log(f"  已导出：{os.path.basename(out_path)}（{len(tables)} 个表段 / 原始表格 {rows} 行，含表头）")
    return {"pdf": pdf_path, "output": out_path, "rows": rows, "blocks": blocks,
            "header": {"title": os.path.splitext(os.path.basename(pdf_path))[0]},
            "layout_mode": layout_mode, "parser_mode": "generic", "table_strategy": table_strategy,
            "warnings": list(dict.fromkeys(warnings))}


def convert(pdf_path, out_dir, progress=None, log=None, layout_mode=None,
            parser_mode="auto", table_strategy="auto"):
    """转换一个 PDF。auto 保守匹配天天采配，否则按实际表格结构导出。"""
    mode = layout_mode or OUTPUT_MODE
    if mode not in ("single", "separate"):
        raise ConvertError(f"未知的输出方式：{mode}")
    if parser_mode not in PARSER_MODES:
        raise ConvertError(f"未知的识别模式：{parser_mode}")
    if table_strategy not in TABLE_STRATEGIES:
        raise ConvertError(f"未知的表格识别策略：{table_strategy}")
    log = log or (lambda *_: None)
    log(f"开始解析：{os.path.basename(pdf_path)}")
    os.makedirs(out_dir, exist_ok=True)
    selected = parser_mode
    if selected == "auto":
        selected = "tiantian" if _matches_tiantian(pdf_path, progress) else "generic"
        log("自动识别结果：" + ("天天采配专用模板" if selected == "tiantian" else "通用 PDF 表格"))
    if selected == "tiantian":
        try:
            return _convert_tiantian(pdf_path, out_dir, progress, log, mode)
        except ConvertError as exc:
            if parser_mode != "auto":
                raise
            warning = f"专用模板无法完整解析，已改用通用模式：{exc}"
            log(warning)
            result = _convert_generic(pdf_path, out_dir, progress, log, mode, table_strategy)
            result["warnings"].insert(0, warning)
            return result
    return _convert_generic(pdf_path, out_dir, progress, log, mode, table_strategy)
