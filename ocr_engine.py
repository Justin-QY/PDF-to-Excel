"""Lazy, reusable local OCR for image-only PDF regions."""

from statistics import median
import threading


MIN_TEXT_SCORE = 0.25
LOW_CONFIDENCE = 0.60

_engine = None
_engine_lock = threading.Lock()
_inference_lock = threading.Lock()


class OCRError(Exception):
    """The local OCR engine could not be loaded or used."""


def _get_engine():
    global _engine
    if _engine is not None:
        return _engine
    with _engine_lock:
        if _engine is not None:
            return _engine
        try:
            from rapidocr_onnxruntime import RapidOCR
        except Exception as exc:
            raise OCRError(
                "扫描件 OCR 组件不可用，请安装 rapidocr-onnxruntime 及运行依赖。"
            ) from exc
        try:
            _engine = RapidOCR()
        except Exception as exc:
            raise OCRError(f"扫描件 OCR 引擎初始化失败：{exc}") from exc
    return _engine


def warm_up():
    """Initialize OCR explicitly for deployment health checks."""
    _get_engine()


def _quadrilateral_bbox(points):
    xs = [float(point[0]) for point in points]
    ys = [float(point[1]) for point in points]
    return min(xs), min(ys), max(xs), max(ys)


def _join_box_text(boxes):
    if not boxes:
        return ""
    texts = []
    previous = None
    for item in boxes:
        if previous is not None:
            gap = item["bbox"][0] - previous["bbox"][2]
            height = median(
                max(1.0, value["bbox"][3] - value["bbox"][1])
                for value in (previous, item)
            )
            if gap > max(3.0, height * 0.35):
                texts.append(" ")
        texts.append(item["text"])
        previous = item
    return "".join(texts).strip()


def group_lines(detections):
    """Group OCR detections into visual lines while retaining geometry."""
    if not detections:
        return []
    heights = [max(1.0, item["bbox"][3] - item["bbox"][1])
               for item in detections]
    tolerance = max(3.0, median(heights) * 0.55)
    lines = []
    for item in sorted(detections,
                       key=lambda value: (value["bbox"][1], value["bbox"][0])):
        if not lines:
            lines.append([item])
            continue
        line_bottom = statistics_median(
            (value["bbox"][3] for value in lines[-1])
        )
        line_top = statistics_median(
            (value["bbox"][1] for value in lines[-1])
        )
        item_center = (item["bbox"][1] + item["bbox"][3]) / 2
        line_center = (line_top + line_bottom) / 2
        if abs(item_center - line_center) <= tolerance:
            lines[-1].append(item)
        else:
            lines.append([item])
    for line in lines:
        line.sort(key=lambda value: value["bbox"][0])
    return lines


def statistics_median(values):
    values = list(values)
    return median(values) if values else 0.0


def recognize(image):
    """Return OCR detections as ``text``, ``score`` and axis-aligned bbox."""
    engine = _get_engine()
    try:
        import numpy as np
        pixels = np.asarray(image.convert("RGB"))
        with _inference_lock:
            result, _ = engine(
                pixels,
                use_det=True,
                use_cls=False,
                use_rec=True,
                text_score=MIN_TEXT_SCORE,
            )
    except OCRError:
        raise
    except Exception as exc:
        raise OCRError(f"扫描件 OCR 识别失败：{exc}") from exc

    detections = []
    for item in result or []:
        if len(item) < 3:
            continue
        points, text, score = item[0], str(item[1]).strip(), float(item[2])
        if not text:
            continue
        detections.append({
            "text": text,
            "score": score,
            "bbox": _quadrilateral_bbox(points),
        })
    return detections


def cell_text(detections):
    """Return cell text, confidence and a tight text bbox."""
    lines = group_lines(detections)
    values = [_join_box_text(line) for line in lines]
    values = [value for value in values if value]
    if not values:
        return None, None, None
    scores = [float(item["score"]) for item in detections]
    left = min(item["bbox"][0] for item in detections)
    top = min(item["bbox"][1] for item in detections)
    right = max(item["bbox"][2] for item in detections)
    bottom = max(item["bbox"][3] for item in detections)
    return "\n".join(values), sum(scores) / len(scores), (left, top, right, bottom)
