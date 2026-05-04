"""
Layout-agnostic image-to-PPTX converter.

This mode does not assume the source image follows any preset layout.
It:
1. runs OCR on the supplied image,
2. inpaints OCR text regions from the raster background,
3. places the cleaned image as the slide background,
4. overlays editable PowerPoint text boxes at the OCR positions.

It is less semantically structured than a hand-tuned template, but it is the
right default for arbitrary infographic images because every layout is inferred
from the provided image itself.
"""

from __future__ import annotations

import argparse
import json
import re
import unicodedata
from pathlib import Path
from zipfile import ZipFile

import cv2
import numpy as np
from PIL import Image
from pptx import Presentation
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from rapidocr_onnxruntime import RapidOCR


ROOT = Path(__file__).resolve().parent


def rgb(hex_color: str) -> RGBColor:
    h = hex_color.strip("#")
    return RGBColor(int(h[:2], 16), int(h[2:4], 16), int(h[4:], 16))


def hex_from_rgb(vals) -> str:
    r, g, b = [int(max(0, min(255, v))) for v in vals]
    return f"{r:02X}{g:02X}{b:02X}"


def infer_text_color(img_rgb: np.ndarray, box) -> str:
    pts = np.array(box, dtype=np.float32)
    x1, y1 = np.floor(pts.min(axis=0)).astype(int)
    x2, y2 = np.ceil(pts.max(axis=0)).astype(int)
    h, w = img_rgb.shape[:2]
    pad = 2
    x1, y1 = max(0, x1 - pad), max(0, y1 - pad)
    x2, y2 = min(w, x2 + pad), min(h, y2 + pad)
    crop = img_rgb[y1:y2, x1:x2]
    if crop.size == 0:
        return "333333"

    sample = crop.reshape(-1, 3).astype(np.float32)
    if len(sample) > 4000:
        sample = sample[np.linspace(0, len(sample) - 1, 4000).astype(int)]

    hsv = cv2.cvtColor(crop, cv2.COLOR_RGB2HSV)
    sat = hsv[:, :, 1]
    blueish = img_rgb[y1:y2, x1:x2]
    if blueish.size > 0:
        blue_mean = float(np.mean(blueish[:, :, 2]))
        red_mean = float(np.mean(blueish[:, :, 0]))
        high_sat_ratio = float(np.mean(sat > 70))
        value_mean = float(np.mean(hsv[:, :, 2]))
        white_ratio = float(np.mean((hsv[:, :, 2] > 230) & (sat < 45)))
        if high_sat_ratio > 0.30 and blue_mean > red_mean + 12 and value_mean < 190 and white_ratio > 0.025:
            return "FFFFFF"

    # Cluster local colors and choose the cluster that contrasts most with the
    # dominant local background. This works for dark text on light backgrounds
    # and white text on dark blue bubbles.
    try:
        criteria = (cv2.TERM_CRITERIA_EPS + cv2.TERM_CRITERIA_MAX_ITER, 30, 0.5)
        _compact, labels, centers = cv2.kmeans(sample, 3, None, criteria, 3, cv2.KMEANS_PP_CENTERS)
        labels = labels.flatten()
        counts = np.bincount(labels, minlength=len(centers))
        dominant = centers[counts.argmax()]
        distances = np.linalg.norm(centers - dominant, axis=1)
        fractions = counts / counts.sum()
        candidates = [i for i in range(len(centers)) if fractions[i] > 0.015]
        if not candidates:
            return "333333"
        # Blue circles often contain white text. If the dominant local color is
        # visibly blue, force white rather than picking a blue shadow cluster.
        white_ratio = float(np.mean((hsv[:, :, 2] > 230) & (sat < 45)))
        if (
            dominant[2] > dominant[0] + 30
            and dominant[2] > dominant[1] + 10
            and np.mean(dominant) < 170
            and white_ratio > 0.025
        ):
            return "FFFFFF"
        bright_candidates = [i for i in candidates if np.mean(centers[i]) > 220]
        if np.mean(dominant) < 210 and bright_candidates:
            pick = max(bright_candidates, key=lambda i: np.mean(centers[i]))
        elif np.mean(dominant) < 185:
            pick = max(candidates, key=lambda i: np.mean(centers[i]))
        else:
            pick = max(candidates, key=lambda i: distances[i])
        color = centers[pick]
        # Avoid picking pale background noise when the actual text is dark.
        if np.mean(color) > 235 and np.mean(dominant) > 235:
            return "333333"
        return hex_from_rgb(color)
    except Exception:
        gray = crop.mean(axis=2)
        dark = crop[gray < 180]
        if len(dark) > 0:
            return hex_from_rgb(np.median(dark.reshape(-1, 3), axis=0))
        return "333333"


def center_in_regions(box, regions) -> bool:
    x1, y1, x2, y2, _tw, _th = box_metrics(box)
    cx, cy = (x1 + x2) / 2, (y1 + y2) / 2
    return any(rx1 <= cx <= rx2 and ry1 <= cy <= ry2 for rx1, ry1, rx2, ry2 in regions)


def split_joined_header_text(text: str) -> list[str]:
    """Split compact table headers that OCR joins into one text run."""
    stripped = text.strip()
    tokens = re.findall(r"[A-Za-z0-9]+(?:_[A-Za-z0-9]+)*(?:[\u4e00-\u9fff]{1,6})?", stripped)
    if len(tokens) < 2 or "".join(tokens) != stripped:
        return []
    token_lengths = [len(t) for t in tokens]
    if max(token_lengths) > 12 or sum(token_lengths) < len(stripped) * 0.75:
        return []
    return tokens


def is_compact_cell_string(text: str) -> bool:
    stripped = text.strip()
    if not 3 <= len(stripped) <= 24:
        return False
    if any(ch.isspace() or unicodedata.category(ch).startswith("P") for ch in stripped):
        return False
    wide_chars = sum(1 for ch in stripped if unicodedata.east_asian_width(ch) in {"W", "F"})
    simple_ascii = sum(1 for ch in stripped if ch.isalnum() and ord(ch) < 128)
    return wide_chars == len(stripped) or simple_ascii == len(stripped)


def infer_matrix_table_regions(img_shape, ocr_items):
    h, w = img_shape[:2]
    regions = []
    for box, text, score in ocr_items:
        if score < 0.45:
            continue
        header_tokens = split_joined_header_text(text)
        if len(header_tokens) >= 3:
            x1, y1, x2, _y2, _tw, _th = box_metrics(box)
            regions.append((
                max(0, x1 - w * 0.015),
                max(0, y1 - h * 0.012),
                min(w, x2 + w * 0.14),
                min(h, h * 0.955),
            ))
    return regions


def should_keep_raster_text(box, text: str, img_shape) -> bool:
    """Keep chart labels/rotated text in the original raster background."""
    h, _w = img_shape[:2]
    x1, y1, x2, y2, text_w, text_h = box_metrics(box)
    lower_half = y1 > h * 0.45
    normalized = text.lower()
    axis_like = "axis" in normalized or "x-" in normalized or "y-" in normalized or "z-" in normalized
    rotated_like = text_h > text_w * 1.35 and text_h > h * 0.055
    return lower_half and (axis_like or rotated_like)


def is_axis_label(text: str) -> bool:
    normalized = text.lower()
    return "axis" in normalized or "x-" in normalized or "y-" in normalized or "z-" in normalized


def should_rotate_axis_label(box, text: str, img_shape) -> bool:
    h, _w = img_shape[:2]
    _x1, y1, _x2, _y2, text_w, text_h = box_metrics(box)
    return y1 > h * 0.45 and is_axis_label(text) and text_h > text_w * 1.25


def boxes_are_near(a, b, x_gap: float, y_gap: float) -> bool:
    ax1, ay1, ax2, ay2 = a
    bx1, by1, bx2, by2 = b
    return not (
        ax2 + x_gap < bx1
        or bx2 + x_gap < ax1
        or ay2 + y_gap < by1
        or by2 + y_gap < ay1
    )


def merge_regions(regions, x_gap: float = 0, y_gap: float = 0):
    merged = []
    for region in regions:
        rx1, ry1, rx2, ry2 = region
        changed = True
        while changed:
            changed = False
            next_regions = []
            for ax1, ay1, ax2, ay2 in merged:
                if boxes_are_near((rx1, ry1, rx2, ry2), (ax1, ay1, ax2, ay2), x_gap, y_gap):
                    rx1, ry1 = min(rx1, ax1), min(ry1, ay1)
                    rx2, ry2 = max(rx2, ax2), max(ry2, ay2)
                    changed = True
                else:
                    next_regions.append((ax1, ay1, ax2, ay2))
            merged = next_regions
        merged.append((rx1, ry1, rx2, ry2))
    return merged


def cluster_text_boxes(boxes, x_gap: float, y_gap: float):
    clusters = []
    for item in boxes:
        x1, y1, x2, y2, *_rest = item
        cluster = [item]
        kept = []
        for existing in clusters:
            if any(boxes_are_near((x1, y1, x2, y2), tuple(b[:4]), x_gap, y_gap) for b in existing):
                cluster.extend(existing)
            else:
                kept.append(existing)
        kept.append(cluster)
        clusters = kept
    return clusters


def cluster_table_score(cluster, w: int, h: int) -> tuple[bool, tuple[int, int, int, int] | None]:
    xs1 = [b[0] for b in cluster]
    ys1 = [b[1] for b in cluster]
    xs2 = [b[2] for b in cluster]
    ys2 = [b[3] for b in cluster]
    x1, y1, x2, y2 = min(xs1), min(ys1), max(xs2), max(ys2)
    bw, bh = x2 - x1, y2 - y1
    if len(cluster) < 5 or bw < w * 0.10 or bh < h * 0.08:
        return False, None

    # Estimate rows/columns from centers. A table-like region has repeated
    # baselines and more than one horizontal slot. This catches dense PPT
    # tables while avoiding ordinary three-item description rows.
    row_bins = set()
    col_bins = set()
    for bx1, by1, bx2, by2, _tw, th, _text in cluster:
        row_bins.add(round(((by1 + by2) / 2) / max(8, h * 0.025)))
        col_bins.add(round(((bx1 + bx2) / 2) / max(12, w * 0.045)))
    looks_table = len(row_bins) >= 4 and len(col_bins) >= 2
    lower_content = y1 > h * 0.38
    wide_dense = len(cluster) >= 8 and bw > w * 0.22 and bh > h * 0.12
    return (lower_content and (looks_table or wide_dense)), (int(x1), int(y1), int(x2), int(y2))


def detect_dense_regions(img_shape, ocr_items, min_items: int = 4):
    """Find table-like/dense text regions that are better kept as raster.

    Dense tables and axis-heavy charts degrade when every OCR line is inpainted
    and reinserted. We preserve those regions from the original image instead.
    """
    h, w = img_shape[:2]
    boxes = []
    for box, text, score in ocr_items:
        if score < 0.45:
            continue
        x1, y1, x2, y2, text_w, text_h = box_metrics(box)
        # Focus on lower/content zones and small-to-medium labels. Large title
        # regions should remain editable.
        if y1 < h * 0.32 and text_h > h * 0.035:
            continue
        if text_h > h * 0.09:
            continue
        boxes.append((x1, y1, x2, y2, text_w, text_h, text))

    if not boxes:
        return []

    regions = []
    clusters = cluster_text_boxes(boxes, x_gap=w * 0.035, y_gap=h * 0.045)
    for cluster in clusters:
        if len(cluster) < min_items:
            continue
        is_table, region = cluster_table_score(cluster, w, h)
        if not is_table or region is None:
            continue
        x1, y1, x2, y2 = region
        pad_x, pad_y = int(w * 0.015), int(h * 0.018)
        regions.append((max(0, x1 - pad_x), max(0, y1 - pad_y), min(w, x2 + pad_x), min(h, y2 + pad_y)))

    return merge_regions(sorted(regions), x_gap=w * 0.02, y_gap=h * 0.02)


def inpaint_text_regions(
    img_bgr: np.ndarray,
    ocr_items,
    preserve_regions=None,
    expand: int = 3,
    preserve_chart_labels: bool = False,
) -> np.ndarray:
    preserve_regions = preserve_regions or []
    mask = np.zeros(img_bgr.shape[:2], dtype=np.uint8)
    for box, _text, score in ocr_items:
        if score < 0.45:
            continue
        if center_in_regions(box, preserve_regions):
            continue
        if preserve_chart_labels and should_keep_raster_text(box, _text, img_bgr.shape):
            continue
        pts = np.array(box, dtype=np.int32)
        cv2.fillPoly(mask, [pts], 255)
    kernel = np.ones((expand, expand), dtype=np.uint8)
    mask = cv2.dilate(mask, kernel, iterations=2)
    return cv2.inpaint(img_bgr, mask, 3, cv2.INPAINT_TELEA)


def normalize_ocr_item(item):
    """Return (box, text, score) across RapidOCR result variants."""
    if len(item) < 3:
        return None
    box = item[0]
    if isinstance(item[1], str):
        text = item[1]
        score = float(item[2])
    else:
        score = float(item[1])
        text = str(item[2])
    return box, text, score


def box_metrics(box):
    pts = np.array(box, dtype=np.float32)
    x1, y1 = pts.min(axis=0)
    x2, y2 = pts.max(axis=0)
    top = np.linalg.norm(pts[1] - pts[0])
    right = np.linalg.norm(pts[2] - pts[1])
    bottom = np.linalg.norm(pts[2] - pts[3])
    left = np.linalg.norm(pts[3] - pts[0])
    text_w = max(top, bottom)
    text_h = max(left, right)
    return x1, y1, x2, y2, text_w, text_h


def make_box(x1, y1, x2, y2):
    return [[x1, y1], [x2, y1], [x2, y2], [x1, y2]]


def expand_ocr_items_for_editing(img_shape, ocr_items):
    """Split OCR runs that represent multiple editable table cells."""
    h, w = img_shape[:2]
    expanded = []
    for box, text, score in ocr_items:
        x1, y1, x2, y2, text_w, text_h = box_metrics(box)
        stripped = text.strip()
        header_tokens = split_joined_header_text(stripped)

        if len(header_tokens) >= 2:
            step = (x2 - x1) / len(header_tokens)
            for i, label in enumerate(header_tokens):
                expanded.append((make_box(x1 + step * i, y1, x1 + step * (i + 1), y2), label, score))
            continue

        if (
            is_compact_cell_string(stripped)
            and text_h > text_w * 2.8
            and y1 > h * 0.35
        ):
            step = (y2 - y1) / len(stripped)
            pad_x = max(text_w * 0.7, w * 0.018)
            cx = (x1 + x2) / 2
            for i, ch in enumerate(stripped):
                cy1 = y1 + step * i
                cy2 = y1 + step * (i + 1)
                expanded.append((make_box(cx - pad_x, cy1, cx + pad_x, cy2), ch, score))
            continue

        expanded.append((box, text, score))
    return expanded

def add_textbox(
    slide,
    text,
    left,
    top,
    width,
    height,
    font_name,
    font_size,
    color_hex,
    bold=False,
    alignment=PP_ALIGN.LEFT,
    rotation=0,
):
    box = slide.shapes.add_textbox(left, top, width, height)
    box.rotation = rotation
    tf = box.text_frame
    tf.clear()
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0)
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = alignment
    run = p.runs[0]
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = rgb(color_hex)
    return box


def convert(
    source: Path,
    output: Path,
    render: Path | None = None,
    font_name="Microsoft YaHei",
    min_conf=0.5,
    min_font_size=5.5,
    max_font_size=44,
    font_scale=1.0,
    preserve_dense: bool = False,
    preserve_chart_labels: bool = False,
):
    source = source.resolve()
    output = output.resolve()
    work_dir = output.parent / ".auto_img2pptx"
    work_dir.mkdir(exist_ok=True)

    ocr = RapidOCR()
    result, _elapsed = ocr(str(source))
    raw_items = result or []
    ocr_items = []
    for item in raw_items:
        normalized = normalize_ocr_item(item)
        if normalized and normalized[2] >= min_conf:
            ocr_items.append(normalized)

    pil_img = Image.open(source).convert("RGB")
    sw, sh = pil_img.size
    canvas_w, canvas_h = 1600, 900
    img_rgb = np.array(pil_img)
    display_items = expand_ocr_items_for_editing(img_rgb.shape, ocr_items)
    matrix_table_regions = infer_matrix_table_regions(img_rgb.shape, ocr_items)
    img_bgr = cv2.cvtColor(img_rgb, cv2.COLOR_RGB2BGR)
    preserve_regions = detect_dense_regions(img_rgb.shape, ocr_items) if preserve_dense else []
    cleaned_bgr = inpaint_text_regions(
        img_bgr,
        ocr_items,
        preserve_regions,
        preserve_chart_labels=preserve_chart_labels,
    )
    cleaned_rgb = cv2.cvtColor(cleaned_bgr, cv2.COLOR_BGR2RGB)
    cleaned = Image.fromarray(cleaned_rgb).resize((canvas_w, canvas_h), Image.Resampling.LANCZOS)
    bg_path = work_dir / f"{output.stem}_background.png"
    cleaned.save(bg_path)

    prs = Presentation()
    prs.slide_width = Inches(13.333333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(str(bg_path), 0, 0, width=prs.slide_width, height=prs.slide_height)

    sx, sy = canvas_w / sw, canvas_h / sh
    px_per_in = canvas_w / 13.333333

    for box, text, score in display_items:
        if center_in_regions(box, preserve_regions):
            continue
        if preserve_chart_labels and should_keep_raster_text(box, text, img_rgb.shape):
            continue
        in_matrix_table = center_in_regions(box, matrix_table_regions)
        x1, y1, x2, y2, text_w, text_h = box_metrics(box)
        x1, x2 = x1 * sx, x2 * sx
        y1, y2 = y1 * sy, y2 * sy
        text_h = text_h * sy
        bw, bh = max(8, x2 - x1), max(8, y2 - y1)
        axis_label = is_axis_label(text)
        rotated_axis = should_rotate_axis_label(box, text, img_rgb.shape)
        if rotated_axis:
            rotation = 270
            font_size = min(12, max(7, text_w * sy * 0.45))
        elif text_h > canvas_h * 0.04:
            font_size = text_h * 0.60
        elif text_h > canvas_h * 0.026:
            font_size = text_h * 0.54
        else:
            font_size = text_h * 0.50
        font_size = max(min_font_size, min(max_font_size, font_size * font_scale))
        if axis_label:
            font_size = min(font_size, 11)
        if in_matrix_table:
            font_size = min(font_size, 11.2)
        # Give text room so PowerPoint metrics do not clip.
        left = Inches((x1 - 1) / px_per_in)
        top = Inches((y1 - bh * 0.18) / px_per_in)
        if rotated_axis:
            width = Inches((bh * 1.15 + 10) / px_per_in)
            height = Inches((bw * 1.15 + 10) / px_per_in)
        else:
            width = Inches((bw * 1.20 + 8) / px_per_in)
            height = Inches((bh * 1.45 + 6) / px_per_in)
        color = infer_text_color(img_rgb, box)
        compact_heading = len(text.replace(" ", "")) <= 12 and font_size >= 12
        if len(text.strip()) == 1 and in_matrix_table:
            font_size = min(font_size, 10.5)
        bold = font_size >= 18 or (compact_heading and not in_matrix_table)
        alignment = PP_ALIGN.CENTER if in_matrix_table or len(text.strip()) <= 4 or rotated_axis else PP_ALIGN.LEFT
        rotation = 270 if rotated_axis else 0
        add_textbox(slide, text, left, top, width, height, font_name, font_size, color, bold, alignment, rotation)

    prs.save(output)

    info = inspect_pptx(output)
    info["ocr_items"] = len(ocr_items)
    info["preserve_regions"] = len(preserve_regions)
    if render:
        info["render"] = export_with_powerpoint(output, render.resolve(), canvas_w, canvas_h)
    return info


def inspect_pptx(pptx_path: Path):
    with ZipFile(pptx_path) as z:
        slide = z.read("ppt/slides/slide1.xml").decode("utf-8")
        media = [n for n in z.namelist() if n.startswith("ppt/media/")]
    return {
        "pptx": str(pptx_path),
        "bytes": pptx_path.stat().st_size,
        "editable_shapes": slide.count("<p:sp>"),
        "pictures": slide.count("<p:pic>"),
        "media_count": len(media),
    }


def export_with_powerpoint(pptx_path: Path, png_path: Path, width=1600, height=900):
    try:
        import win32com.client  # type: ignore
    except Exception as exc:
        return {"ok": False, "reason": f"pywin32 unavailable: {exc}"}
    app = None
    pres = None
    try:
        app = win32com.client.Dispatch("PowerPoint.Application")
        app.Visible = True
        pres = app.Presentations.Open(str(pptx_path), ReadOnly=True, Untitled=False, WithWindow=False)
        pres.Slides(1).Export(str(png_path), "PNG", width, height)
        return {"ok": True, "render_png": str(png_path)}
    except Exception as exc:
        return {"ok": False, "reason": str(exc)}
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("source", type=Path, nargs="?")
    parser.add_argument("--config", type=Path, help="optional JSON config file")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--render", type=Path)
    parser.add_argument("--font")
    parser.add_argument("--min-conf", type=float)
    parser.add_argument("--min-font-size", type=float)
    parser.add_argument("--max-font-size", type=float)
    parser.add_argument("--font-scale", type=float)
    parser.add_argument("--preserve-dense", action="store_true", help="keep dense table-like regions as raster")
    parser.add_argument("--preserve-chart-labels", action="store_true", help="keep rotated/axis labels as raster")
    parser.add_argument("--no-render", action="store_true")
    args = parser.parse_args()

    config = {}
    if args.config:
        config = json.loads(args.config.read_text(encoding="utf-8"))

    source = args.source or Path(config.get("source", ""))
    if not str(source):
        parser.error("source image is required, either as an argument or in --config")

    output = args.output or Path(config.get("output", ROOT / "auto_output.pptx"))
    render = args.render or Path(config.get("render", ROOT / "auto_render.png"))
    no_render = args.no_render or bool(config.get("no_render", False))

    info = convert(
        source,
        output,
        None if no_render else render,
        args.font or config.get("font", "Microsoft YaHei"),
        args.min_conf if args.min_conf is not None else float(config.get("min_conf", 0.5)),
        args.min_font_size if args.min_font_size is not None else float(config.get("min_font_size", 5.5)),
        args.max_font_size if args.max_font_size is not None else float(config.get("max_font_size", 44)),
        args.font_scale if args.font_scale is not None else float(config.get("font_scale", 1.0)),
        args.preserve_dense or bool(config.get("preserve_dense", False)),
        args.preserve_chart_labels or bool(config.get("preserve_chart_labels", False)),
    )
    print(json.dumps(info, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()

