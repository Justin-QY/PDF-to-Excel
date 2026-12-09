"""Recover ruled tables and page text from rasterized PDF pages.

The workflow is deliberately geometric: OpenCV detects the ruling and encloses
each cell interior, then OCR is run once for the page and its text boxes are
assigned to those cells. This preserves merged cells and avoids one expensive
OCR model invocation per Excel cell.
"""

from statistics import median

import ocr_engine


class ScanTableError(Exception):
    """A raster page cannot be interpreted with the local OCR pipeline."""


def _cluster(values, tolerance):
    values = sorted(float(value) for value in values)
    clusters = []
    for value in values:
        if not clusters or value - clusters[-1][-1] > tolerance:
            clusters.append([value])
        else:
            clusters[-1].append(value)
    return [round(sum(group) / len(group), 2) for group in clusters]


def _nearest(values, target):
    return min(range(len(values)), key=lambda index: abs(values[index] - target))


def _inside_any(bbox, candidates):
    cx = (bbox[0] + bbox[2]) / 2
    cy = (bbox[1] + bbox[3]) / 2
    return any(left <= cx <= right and top <= cy <= bottom
               for left, top, right, bottom in candidates)


def _overlaps(left, top, right, bottom, candidates):
    area = max(1, (right - left) * (bottom - top))
    for other_left, other_top, other_right, other_bottom in candidates:
        overlap = max(0, min(right, other_right) - max(left, other_left))
        overlap *= max(0, min(bottom, other_bottom) - max(top, other_top))
        if overlap / area >= 0.35:
            return True
    return False


def _line_fragments(mask, orientation, scale_x, scale_y):
    import cv2

    contours, _ = cv2.findContours(mask, cv2.RETR_EXTERNAL,
                                   cv2.CHAIN_APPROX_SIMPLE)
    fragments = []
    for contour in contours:
        x, y, width, height = cv2.boundingRect(contour)
        if orientation == "h":
            if width < 8:
                continue
            fragments.append({
                "orientation": "h",
                "x0": x * scale_x,
                "x1": (x + width) * scale_x,
                "top": (y + height / 2) * scale_y,
                "bottom": (y + height / 2) * scale_y,
                "width": max(0.75, height * scale_y),
            })
        else:
            if height < 8:
                continue
            fragments.append({
                "orientation": "v",
                "x0": (x + width / 2) * scale_x,
                "x1": (x + width / 2) * scale_x,
                "top": y * scale_y,
                "bottom": (y + height) * scale_y,
                "width": max(0.75, width * scale_x),
            })
    return fragments


def _cell_rectangles(background, table_rect, table_area):
    import cv2
    import numpy as np

    left, top, right, bottom = table_rect
    count, _, stats, _ = cv2.connectedComponentsWithStats(background, 8)
    cells = []
    for index in range(1, count):
        x, y, width, height, area = (int(value) for value in stats[index])
        cell_right, cell_bottom = x + width, y + height
        if (width < 8 or height < 5 or area < 24
                or x < left or y < top
                or cell_right > right or cell_bottom > bottom):
            continue
        fill = area / float(max(1, width * height))
        if fill < 0.35 or area >= table_area * 0.92:
            continue
        cells.append((x, y, cell_right, cell_bottom))
    if not cells:
        return []

    # Expand the enclosed white component to the center of its ruling.
    padded = [(x - 1, y - 1, right + 1, bottom + 1)
              for x, y, right, bottom in cells]
    xs = _cluster([value for rect in padded for value in (rect[0], rect[2])], 3)
    ys = _cluster([value for rect in padded for value in (rect[1], rect[3])], 3)
    normalized = []
    for x0, y0, x1, y1 in padded:
        normalized.append((
            xs[_nearest(xs, x0)],
            ys[_nearest(ys, y0)],
            xs[_nearest(xs, x1)],
            ys[_nearest(ys, y1)],
        ))
    # Duplicate interiors can occur around thick strokes.
    return list(dict.fromkeys(normalized))


def _cell_detections(detections, rect):
    left, top, right, bottom = rect
    return [
        item for item in detections
        if left <= (item["bbox"][0] + item["bbox"][2]) / 2 <= right
        and top <= (item["bbox"][1] + item["bbox"][3]) / 2 <= bottom
    ]


def _build_table(cells, detections, page_number, scale_x, scale_y):
    xs_px = _cluster([value for cell in cells for value in (cell[0], cell[2])], 3)
    ys_px = _cluster([value for cell in cells for value in (cell[1], cell[3])], 3)
    if len(xs_px) < 2 or len(ys_px) < 2:
        return None
    rows = [[None] * (len(xs_px) - 1) for _ in range(len(ys_px) - 1)]
    boxes = [[None] * (len(xs_px) - 1) for _ in range(len(ys_px) - 1)]
    styles = [[None] * (len(xs_px) - 1) for _ in range(len(ys_px) - 1)]
    merges = []
    low_confidence = 0
    recognized = 0
    for cell in cells:
        c0, c1 = _nearest(xs_px, cell[0]), _nearest(xs_px, cell[2]) - 1
        r0 = _nearest(ys_px, cell[1])
        r1 = _nearest(ys_px, cell[3]) - 1
        if c1 < c0 or r1 < r0:
            continue
        matches = _cell_detections(detections, cell)
        value, score, text_bbox = ocr_engine.cell_text(matches)
        cell_x0 = xs_px[c0] * scale_x
        cell_top = ys_px[r0] * scale_y
        cell_x1 = xs_px[c1 + 1] * scale_x
        cell_bottom = ys_px[r1 + 1] * scale_y
        if text_bbox is None:
            text_bbox = cell
        mapped_text_bbox = (
            text_bbox[0] * scale_x,
            text_bbox[1] * scale_y,
            text_bbox[2] * scale_x,
            text_bbox[3] * scale_y,
        )
        line_heights = [
            max(1.0, item["bbox"][3] - item["bbox"][1])
            for item in matches
        ]
        size = median(line_heights) * scale_y * 0.78 if line_heights else 10
        rows[r0][c0] = value
        boxes[r0][c0] = (cell_x0, cell_top, cell_x1, cell_bottom)
        styles[r0][c0] = {
            "font": None,
            "size": round(max(6.0, min(40.0, size)), 2),
            "bold": False,
            "text_bbox": mapped_text_bbox,
        }
        if value:
            recognized += 1
            if score is not None and score < ocr_engine.LOW_CONFIDENCE:
                low_confidence += 1
        if r0 != r1 or c0 != c1:
            merges.append((r0, c0, r1, c1))
    if not any(value for row in rows for value in row):
        return None
    return {
        "page": page_number,
        "rows": rows,
        "ncol": len(xs_px) - 1,
        "bbox": (
            min(xs_px) * scale_x,
            min(ys_px) * scale_y,
            max(xs_px) * scale_x,
            max(ys_px) * scale_y,
        ),
        "strategy": "ocr",
        "merges": list(dict.fromkeys(merges)),
        "row_edges": [value * scale_y for value in ys_px],
        "col_edges": [value * scale_x for value in xs_px],
        "boxes": boxes,
        "styles": styles,
        "ocr_cells": recognized,
        "ocr_low_confidence": low_confidence,
    }


def extract_scanned_page(page, page_number, image_regions=None):
    """Return OCR tables/details and warnings for the page's raster regions."""
    try:
        import cv2
        import numpy as np
    except Exception as exc:
        raise ScanTableError("扫描件图像分析组件不可用，请安装 OpenCV。") from exc

    image = page.to_image(resolution=200).original.convert("RGB")
    pixels = np.asarray(image)
    gray = cv2.cvtColor(pixels, cv2.COLOR_RGB2GRAY)
    binary = cv2.threshold(
        gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU
    )[1]
    height, width = binary.shape[:2]
    horizontal_kernel = cv2.getStructuringElement(
        cv2.MORPH_RECT, (max(16, width // 45), 1)
    )
    vertical_kernel = cv2.getStructuringElement(
        cv2.MORPH_RECT, (1, max(16, height // 65))
    )
    horizontal = cv2.morphologyEx(
        binary, cv2.MORPH_OPEN, horizontal_kernel
    )
    vertical = cv2.morphologyEx(
        binary, cv2.MORPH_OPEN, vertical_kernel
    )
    ruled = cv2.bitwise_or(horizontal, vertical)
    connected = cv2.dilate(ruled, np.ones((2, 2), dtype=np.uint8))

    scale_x = page.width / width
    scale_y = page.height / height
    regions = image_regions or [(0, 0, page.width, page.height)]
    pixel_regions = [
        (max(0, round(left / scale_x)), max(0, round(top / scale_y)),
         min(width, round(right / scale_x)), min(height, round(bottom / scale_y)))
        for left, top, right, bottom in regions
    ]

    contours, _ = cv2.findContours(
        connected, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE
    )
    candidate_rects = []
    for contour in contours:
        x, y, rect_width, rect_height = cv2.boundingRect(contour)
        if (rect_width < max(30, width * 0.055)
                or rect_height < max(14, height * 0.012)
                or rect_width * rect_height < width * height * 0.001):
            continue
        rect = (x, y, x + rect_width, y + rect_height)
        if not _overlaps(*rect, pixel_regions):
            continue
        candidate_rects.append(rect)
    if not candidate_rects:
        return [], [], [], ["未识别到完整的框线表格。"], 0

    detections = ocr_engine.recognize(image)
    background = cv2.bitwise_not(connected)
    tables, cells_all = [], []
    for rect in candidate_rects:
        left, top, right, bottom = rect
        table_area = max(1, (right - left) * (bottom - top))
        cells = _cell_rectangles(background, rect, table_area)
        if len(cells) < 2:
            continue
        table = _build_table(
            cells, detections, page_number, scale_x, scale_y
        )
        if table:
            tables.append(table)
            cells_all.extend(cells)

    filtered_fragments = []
    for orientation, mask in (("h", horizontal), ("v", vertical)):
        fragments = _line_fragments(mask, orientation, scale_x, scale_y)
        for fragment in fragments:
            if orientation == "h":
                left, right = fragment["x0"], fragment["x1"]
                top = fragment["top"]
                bottom = fragment["bottom"]
            else:
                left = right = fragment["x0"]
                top, bottom = fragment["top"], fragment["bottom"]
            center_x, center_y = (left + right) / 2, (top + bottom) / 2
            if any(region[0] <= center_x <= region[2]
                   and region[1] <= center_y <= region[3]
                   for region in regions):
                filtered_fragments.append(fragment)

    blocks = []
    low_confidence = 0
    for item in detections:
        left, top, right, bottom = item["bbox"]
        if image_regions and not any(
                region[0] <= (left + right) / 2 * scale_x <= region[2]
                and region[1] <= (top + bottom) / 2 * scale_y <= region[3]
                for region in regions):
            continue
        if item["score"] < ocr_engine.LOW_CONFIDENCE:
            low_confidence += 1
        if _inside_any(item["bbox"], cells_all):
            continue
        text_height = max(1.0, bottom - top)
        blocks.append({
            "text": item["text"],
            "bbox": (
                left * scale_x,
                top * scale_y,
                right * scale_x,
                bottom * scale_y,
            ),
            "style": {
                "font": None,
                "size": round(max(6.0, min(40.0, text_height * scale_y * 0.78)), 2),
                "bold": False,
                "text_bbox": (
                    left * scale_x,
                    top * scale_y,
                    right * scale_x,
                    bottom * scale_y,
                ),
            },
        })

    warnings = []
    if tables:
        warnings.append(
            f"第 {page_number} 页检测到图片表格，已使用本地 OCR 识别；"
            "请核对文字、数字和小数点。"
        )
    else:
        warnings.append(
            f"第 {page_number} 页图片区域未识别到完整的框线表格，"
            "请检查扫描清晰度和表格边框。"
        )
    if low_confidence:
        warnings.append(
            f"第 {page_number} 页有 {low_confidence} 个 OCR 文字区域置信度较低，请重点核对。"
        )
    return tables, blocks, filtered_fragments, warnings, len(detections)
