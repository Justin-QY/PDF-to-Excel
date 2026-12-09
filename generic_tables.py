"""Extract common text-PDF tables without domain-specific column assumptions.

Ruled tables use pdfplumber's geometric cells. Borderless tables require repeated
columns separated by visible horizontal whitespace. Image-only pages use local
line detection followed by OCR inside the recovered cells.
"""

from collections import Counter
from statistics import median

import pdfplumber


class GenericTableError(Exception):
    """A PDF cannot be interpreted as an editable text table."""


def _inside(word, bbox):
    x = (word["x0"] + word["x1"]) / 2
    y = (word["top"] + word["bottom"]) / 2
    return bbox[0] - 1 <= x <= bbox[2] + 1 and bbox[1] - 1 <= y <= bbox[3] + 1


def _text_style(chars):
    """Return compact font hints while keeping the source geometry in control."""
    visible = [char for char in chars if char.get("text", "").strip()]
    if not visible:
        return {"font": None, "size": None, "bold": False}
    fonts = Counter(char.get("fontname") or "" for char in visible)
    font = fonts.most_common(1)[0][0]
    size = median(float(char.get("size") or 10) for char in visible)
    folded = font.casefold()
    return {
        "font": font,
        "size": round(size, 2),
        "bold": any(word in folded for word in ("bold", "heavy", "black")),
        "text_bbox": (
            min(char["x0"] for char in visible),
            min(char["top"] for char in visible),
            max(char["x1"] for char in visible),
            max(char["bottom"] for char in visible),
        ),
    }


def _value_with_underlines(page, cell, value):
    """Turn short decorative PDF rules inside a cell back into underscore text."""
    x0, top, x1, bottom = cell
    segments = [
        line for line in page.lines
        if (abs(line.get("top", 0) - line.get("bottom", 1)) < 0.2
            and 2.5 < line["x1"] - line["x0"] < 42
            and x0 - 1 <= line["x0"] and line["x1"] <= x1 + 1
            and top + 2 < line["top"] < bottom - 2)
    ]
    if not segments:
        return value
    chars = [
        char for char in page.chars
        if char.get("text", "").strip()
        and x0 - 1 <= (char["x0"] + char["x1"]) / 2 <= x1 + 1
        and top - 1 <= (char["top"] + char["bottom"]) / 2 <= bottom + 1
    ]
    if not chars:
        widths = [max(2, round((line["x1"] - line["x0"]) / 5)) for line in segments]
        return " ".join("_" * width for width in widths)

    lines = []
    for char_line in _word_lines(chars):
        line_top = min(char["top"] for char in char_line)
        line_bottom = max(char["bottom"] for char in char_line)
        line_segments = [
            segment for segment in segments
            if line_top - 2 <= segment["top"] <= line_bottom + 2
        ]
        size = median(float(char.get("size") or 10) for char in char_line)
        median_width = median(max(1, char["x1"] - char["x0"]) for char in char_line)
        tokens = [
            (char["x0"], 0, char["text"], char["x1"])
            for char in char_line
        ]
        for segment in line_segments:
            width = max(
                2,
                min(12, round((segment["x1"] - segment["x0"]) /
                              max(4.0, size * 0.48))),
            )
            tokens.append((segment["x0"], 1, "_" * width, segment["x1"]))
        tokens.sort(key=lambda token: (token[0], token[1]))
        rendered, previous_right = [], None
        for token_x, _, text, token_right in tokens:
            if (rendered and previous_right is not None
                    and token_x - previous_right > max(2.2, median_width * 0.55)
                    and rendered[-1] != " "):
                rendered.append(" ")
            rendered.append(text)
            previous_right = max(previous_right or token_right, token_right)
        line = "".join(rendered).strip()
        if line:
            lines.append(line)
    return "\n".join(lines) if lines else value


def _ruled_tables(page, number):
    found = []
    settings = {"vertical_strategy": "lines", "horizontal_strategy": "lines",
                "snap_tolerance": 3, "join_tolerance": 3, "intersection_tolerance": 5}
    for table in page.find_tables(settings):
        if not table.cells:
            continue
        xs = sorted({edge for cell in table.cells for edge in (cell[0], cell[2])})
        ys = sorted({edge for cell in table.cells for edge in (cell[1], cell[3])})
        if len(xs) < 3 or len(ys) < 2:
            continue
        rows = [[None] * (len(xs) - 1) for _ in range(len(ys) - 1)]
        boxes = [[None] * (len(xs) - 1) for _ in range(len(ys) - 1)]
        styles = [[None] * (len(xs) - 1) for _ in range(len(ys) - 1)]
        merges = []
        extracted = table.extract(x_tolerance=3, y_tolerance=3)
        for source_row, values in zip(table.rows, extracted):
            for cell, value in zip(source_row.cells, values):
                if cell is None:
                    continue
                r0, r1 = ys.index(cell[1]), ys.index(cell[3]) - 1
                c0, c1 = xs.index(cell[0]), xs.index(cell[2]) - 1
                value = value.strip() if value and value.strip() else None
                rows[r0][c0] = _value_with_underlines(page, cell, value)
                boxes[r0][c0] = (cell[0], cell[1], cell[2], cell[3])
                styles[r0][c0] = _text_style(
                    char for char in page.chars
                    if cell[0] - 1 <= (char["x0"] + char["x1"]) / 2 <= cell[2] + 1
                    and cell[1] - 1 <= (char["top"] + char["bottom"]) / 2 <= cell[3] + 1
                )
                if r0 != r1 or c0 != c1:
                    merges.append((r0, c0, r1, c1))
        if not any(value for row in rows for value in row):
            continue
        found.append({"page": number, "rows": rows, "ncol": len(xs) - 1,
                      "bbox": tuple(table.bbox), "strategy": "lines",
                      "merges": list(dict.fromkeys(merges)),
                      "row_edges": ys, "col_edges": xs,
                      "boxes": boxes, "styles": styles})
    return found


def _word_lines(words):
    """Group words on visual baselines, without relying on PDF stream order."""
    if not words:
        return []
    height = median(max(1, w["bottom"] - w["top"]) for w in words)
    tolerance = max(2.5, height * 0.3)
    lines = []
    for word in sorted(words, key=lambda w: (w["top"], w["x0"])):
        if not lines or abs(word["top"] - lines[-1][0]["top"]) > tolerance:
            lines.append([word])
        else:
            lines[-1].append(word)
    return [sorted(line, key=lambda w: w["x0"]) for line in lines]


def _chunks(line):
    """Keep ordinary intra-cell word spacing; only wide gaps create a column."""
    height = median(max(1, w["bottom"] - w["top"]) for w in line)
    min_gap = max(12, height * 1.3)
    chunks = []
    for word in line:
        if chunks and word["x0"] - chunks[-1]["x1"] < min_gap:
            current = chunks[-1]
            gap = word["x0"] - current["x1"]
            current["text"] += (" " if gap > 1 else "") + word["text"]
            current["x1"] = max(current["x1"], word["x1"])
            current["bottom"] = max(current["bottom"], word["bottom"])
        else:
            chunks.append({k: word[k] for k in ("x0", "x1", "top", "bottom", "text")})
    return chunks


def _column_regions(parts):
    columns = []
    for part in sorted(parts, key=lambda part: part["x0"]):
        if columns and part["x0"] <= columns[-1][1] + 3:
            columns[-1][1] = max(columns[-1][1], part["x1"])
        else:
            columns.append([part["x0"], part["x1"]])
    return columns


def _text_candidate(lines, number):
    # A single line (or a paragraph with only one widely spaced line) is not
    # enough evidence for an aligned table.
    if sum(len(line) >= 2 for line in lines) < 2:
        return None
    parts = [part for line in lines for part in line]
    columns = _column_regions(parts)
    if len(columns) < 2:
        return None
    rows, supports = [], [0] * len(columns)
    boxes = [[None] * len(columns) for _ in lines]
    styles = [[None] * len(columns) for _ in lines]
    for line in lines:
        row = [None] * len(columns)
        for part in line:
            ci = next((i for i, (left, right) in enumerate(columns)
                       if left - 1 <= part["x0"] and part["x1"] <= right + 1), None)
            if ci is None or row[ci] is not None:
                return None
            row[ci] = part["text"]
            boxes[len(rows)][ci] = (part["x0"], part["top"], part["x1"], part["bottom"])
            styles[len(rows)][ci] = {
                "font": None,
                "size": round(max(1, part["bottom"] - part["top"]), 2),
                "bold": False,
                "text_bbox": (part["x0"], part["top"], part["x1"], part["bottom"]),
            }
            supports[ci] += 1
        rows.append(row)
    # At least two column positions must recur, including for short tables.
    if sum(count >= 2 for count in supports) < 2:
        return None
    if sum(sum(bool(value) for value in row) >= 2 for row in rows) < 2:
        return None
    xs = [left for left, _ in columns] + [columns[-1][1]]
    line_bounds = [
        (min(part["top"] for part in line), max(part["bottom"] for part in line))
        for line in lines
    ]
    ys = [line_bounds[0][0]]
    ys.extend(
        (line_bounds[index][1] + line_bounds[index + 1][0]) / 2
        for index in range(len(line_bounds) - 1)
    )
    ys.append(line_bounds[-1][1])
    return {
        "page": number,
        "rows": rows,
        "ncol": len(columns),
        "bbox": (min(p["x0"] for p in parts), min(p["top"] for p in parts),
                 max(p["x1"] for p in parts), max(p["bottom"] for p in parts)),
        "strategy": "text",
        "merges": [],
        "row_edges": ys,
        "col_edges": xs,
        "boxes": boxes,
        "styles": styles,
    }


def _aligned_tables(words, number):
    found, group, previous = [], [], None
    for line in _word_lines(words):
        chunks = _chunks(line)
        height = median(max(1, w["bottom"] - w["top"]) for w in line)
        top = min(w["top"] for w in line)
        # Generous enough for normal padded rows, but split distant tables.
        if previous is not None and top - previous > max(36, height * 4):
            table = _text_candidate(group, number)
            if table:
                found.append(table)
            group = []
        if len(chunks) == 1 and len(group) >= 2:
            # A full-width note/paragraph below a table must not collapse its
            # columns and make the entire table disappear. A short singleton
            # within one column stays as an original sparse row/continuation.
            part = chunks[0]
            columns = _column_regions([p for row in group for p in row])
            crossings = sum(part["x0"] < right and part["x1"] > left
                            for left, right in columns)
            if crossings >= 2:
                table = _text_candidate(group, number)
                if table:
                    found.append(table)
                group = []
        if len(chunks) >= 2 or group:
            group.append(chunks)
        previous = top
    table = _text_candidate(group, number)
    if table:
        found.append(table)
    return found


def _possibly_incomplete_grid(page, tables, words):
    """Detect evidence that closed cells cover only part of a ruled table.

    pdfplumber can return a valid smaller grid when an outer border is missing.
    Report that uncertainty instead of silently accepting the closed portion.
    Text already covered by another extracted table does not count as residual.
    """
    residual = [word for word in words
                if not any(_inside(word, table["bbox"]) for table in tables)]
    for table in tables:
        if table["strategy"] != "lines":
            continue
        left, top, right, bottom = table["bbox"]
        extended_h, extended_v = set(), set()
        for edge in page.edges:
            if edge.get("orientation") == "h" and top - 3 <= edge["top"] <= bottom + 3:
                if (edge["x0"] <= right and edge["x1"] >= left
                        and (edge["x0"] < left - 5 or edge["x1"] > right + 5)):
                    extended_h.add(round(edge["top"]))
            if edge.get("orientation") == "v" and left - 3 <= edge["x0"] <= right + 3:
                if (edge["top"] <= bottom and edge["bottom"] >= top
                        and (edge["top"] < top - 5 or edge["bottom"] > bottom + 5)):
                    extended_v.add(round(edge["x0"]))
        if len(extended_h) >= 2 or len(extended_v) >= 2:
            return True

        # A repeated residual column just outside the grid is another strong
        # signal, even if the PDF omits the extended portions of the rules.
        margin_x = max(36, (right - left) / table["ncol"] * 1.5)
        for side in ("left", "right"):
            nearby = [word for word in residual
                      if top <= (word["top"] + word["bottom"]) / 2 <= bottom
                      and ((left - margin_x <= word["x0"] < left) if side == "left"
                           else (right < word["x0"] <= right + margin_x))]
            lines = _word_lines(nearby)
            if len(lines) >= 2:
                parts = [part for line in lines for part in _chunks(line)]
                for start in (part["x0"] for part in parts):
                    if sum(any(abs(word["x0"] - start) <= 4 for word in line)
                           for line in lines) >= 2:
                        return True

        margin_y = max(18, (bottom - top) / max(1, len(table["rows"])) * 1.5)
        # A short final row may have no closing border at all. Require at
        # least two separated cells, so ordinary full-width prose stays out.
        nearby = [word for word in residual
                  if left <= (word["x0"] + word["x1"]) / 2 <= right
                  and (bottom < word["top"] <= bottom + margin_y
                       or top - margin_y <= word["bottom"] < top)]
        if any(len(_chunks(line)) >= 2 for line in _word_lines(nearby)):
            return True
    return False


def _page_details(page, number, tables, words):
    """Snapshot source text and rules outside tables for a faithful page export."""
    chars = [char for char in page.chars if char.get("text", "").strip()]
    outside_words = [word for word in words
                     if not any(_inside(word, table["bbox"]) for table in tables)]
    blocks = []
    for line in _word_lines(outside_words):
        line_chars = [
            char for char in chars
            if min(word["top"] for word in line) - 2
            <= (char["top"] + char["bottom"]) / 2
            <= max(word["bottom"] for word in line) + 2
        ]
        for part in _chunks(line):
            part_chars = [
                char for char in line_chars
                if part["x0"] - 1 <= (char["x0"] + char["x1"]) / 2 <= part["x1"] + 1
            ]
            text = part["text"].strip()
            if not text:
                continue
            blocks.append({
                "text": text,
                "bbox": (part["x0"], part["top"], part["x1"], part["bottom"]),
                "style": _text_style(part_chars),
            })

    edges = []
    for edge in page.edges:
        orientation = edge.get("orientation")
        if orientation not in ("h", "v"):
            continue
        edges.append({
            "orientation": orientation,
            "x0": float(edge["x0"]),
            "x1": float(edge["x1"]),
            "top": float(edge["top"]),
            "bottom": float(edge["bottom"]),
            "width": float(edge.get("linewidth") or 0.75),
        })
    return {
        "number": number,
        "width": float(page.width),
        "height": float(page.height),
        "tables": tables,
        "text_blocks": blocks,
        "edges": edges,
    }


def _large_image_regions(page):
    threshold = page.width * page.height * 0.1
    return [
        (float(image["x0"]), float(image["top"]),
         float(image["x1"]), float(image["bottom"]))
        for image in page.images
        if (image["x1"] - image["x0"]) * (image["bottom"] - image["top"])
        > threshold
    ]


def _bbox_overlap(left, right):
    overlap = max(0, min(left[2], right[2]) - max(left[0], right[0]))
    overlap *= max(0, min(left[3], right[3]) - max(left[1], right[1]))
    area = max(1, (left[2] - left[0]) * (left[3] - left[1]))
    return overlap / area


def _scan_page(page, index, image_regions):
    """Recover raster tables through geometry first and OCR second."""
    try:
        from scan_tables import ScanTableError, extract_scanned_page
        return extract_scanned_page(page, index, image_regions=image_regions), None
    except ScanTableError as exc:
        return None, str(exc)
    except Exception as exc:
        return None, f"扫描件 OCR 处理失败：{exc}"


def _extract_document(pdf_path, strategy="auto", progress=None, log=None):
    """Return page geometry, retained table rows and conversion warnings.

    Each table has page (one-based), rows, ncol, bbox, strategy and optional
    zero-based inclusive merges. Pages without usable tables are never silent.
    """
    if strategy not in ("auto", "lines", "text"):
        raise GenericTableError(f"未知的表格识别策略：{strategy}")
    log = log or (lambda *_: None)
    tables, pages, warnings = [], [], []
    try:
        with pdfplumber.open(pdf_path) as pdf:
            if not pdf.pages:
                raise GenericTableError("PDF 没有可读取的页面。")
            for index, page in enumerate(pdf.pages, 1):
                if progress:
                    progress(index - 1, len(pdf.pages), f"提取第 {index}/{len(pdf.pages)} 页表格")
                page_chars = [char for char in page.chars
                              if char.get("text", "").strip()]
                large_images = _large_image_regions(page)
                if not page_chars:
                    if page.images:
                        scanned, scan_error = _scan_page(
                            page, index, large_images or None
                        )
                        if scanned:
                            scan_tables, scan_blocks, scan_edges, scan_warnings, _ = scanned
                            if scan_tables:
                                tables.extend(scan_tables)
                                for table in scan_tables:
                                    log(
                                        f"  第 {index} 页：OCR {table['ncol']} 列 / "
                                        f"{len(table['rows'])} 行"
                                    )
                                pages.append({
                                    "number": index,
                                    "width": float(page.width),
                                    "height": float(page.height),
                                    "tables": scan_tables,
                                    "text_blocks": scan_blocks,
                                    "edges": scan_edges,
                                })
                            warnings.extend(scan_warnings)
                        else:
                            warnings.append(
                                f"第 {index} 页扫描件 OCR 未完成：{scan_error}；该页未转换。"
                            )
                    else:
                        warnings.append(f"第 {index} 页为空白页或文字已转为图形，没有可提取的表格；该页未转换。")
                    page.close()
                    continue
                page_tables = _ruled_tables(page, index) if strategy in ("auto", "lines") else []
                words = page.extract_words(x_tolerance=3, y_tolerance=3)
                if strategy in ("auto", "text"):
                    remaining_words = [word for word in words
                                       if not any(_inside(word, table["bbox"]) for table in page_tables)]
                    page_tables.extend(_aligned_tables(remaining_words, index))
                    if strategy == "text" and not page_tables:
                        page_tables = _ruled_tables(page, index)
                        if page_tables:
                            warnings.append(f"第 {index} 页未找到可用的无框线表格，"
                                            "检测到框线表格，已自动按框线提取；请核对转换结果。")
                scan_blocks, scan_edges = [], []
                if large_images:
                    scanned, scan_error = _scan_page(page, index, large_images)
                    if scanned:
                        scan_tables, scan_blocks, scan_edges, scan_warnings, _ = scanned
                        for table in scan_tables:
                            if not any(
                                _bbox_overlap(table["bbox"], existing["bbox"]) >= 0.35
                                for existing in page_tables
                            ):
                                page_tables.append(table)
                        warnings.extend(scan_warnings)
                    elif scan_error:
                        warnings.append(
                            f"第 {index} 页图片区域 OCR 未完成：{scan_error}；"
                            "请核对图片内表格是否遗漏。"
                        )
                page_tables.sort(key=lambda table: (table["bbox"][1], table["bbox"][0]))
                if _possibly_incomplete_grid(page, page_tables, words):
                    warnings.append(f"第 {index} 页表格边框可能不完整，检测到网格外延伸的线条或对齐文字，"
                                    "可能有行或列未提取；请核对原 PDF，并尝试“无框线 / 文字对齐”策略重新转换。")
                if not page_tables:
                    warnings.append(f"第 {index} 页未识别到可用表格，已保留表外文字；"
                                    "请检查表格边框或尝试其他识别策略。")
                else:
                    for table in page_tables:
                        strategy_label = {
                            "lines": "有框线",
                            "text": "文字对齐",
                            "ocr": "OCR",
                        }[table["strategy"]]
                        log(f"  第 {index} 页：{table['ncol']} 列 / {len(table['rows'])} 行"
                            f"（{strategy_label}）")
                    if any(table["strategy"] == "text" for table in page_tables):
                        warnings.append(f"第 {index} 页含按文字对齐推断的表格，请核对列划分；多行单元格和复杂表头可能需要手动整理。")
                    tables.extend(page_tables)
                page_details = _page_details(page, index, page_tables, words)
                page_details["text_blocks"].extend(scan_blocks)
                page_details["edges"].extend(scan_edges)
                pages.append(page_details)
                page.close()
    except GenericTableError:
        raise
    except Exception as exc:
        raise GenericTableError(f"无法读取 PDF 表格：{exc}") from exc
    if not tables:
        details = "；".join(warnings[:5])
        raise GenericTableError("未识别到可转换的表格。请检查表格边框、扫描清晰度，"
                                "或尝试其他识别策略。"
                                + (" " + details if details else ""))
    if progress:
        progress(1, 1, f"已提取 {len(tables)} 个表段")
    return pages, tables, warnings


def extract_pages(pdf_path, strategy="auto", progress=None, log=None):
    """Return source pages with tables plus the flattened table list and warnings."""
    return _extract_document(pdf_path, strategy=strategy, progress=progress, log=log)


def extract_tables(pdf_path, strategy="auto", progress=None, log=None):
    """Compatibility wrapper returning only the flattened table list and warnings."""
    _, tables, warnings = _extract_document(
        pdf_path, strategy=strategy, progress=progress, log=log
    )
    return tables, warnings
