from __future__ import annotations

from collections import Counter
from dataclasses import dataclass
import gc
import io
import math
from pathlib import Path
import re
from typing import Callable, Literal
import uuid
import zipfile

from PIL import Image, ImageChops
from pptx import Presentation
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Emu
import pymupdf as fitz

PT_PER_INCH = 72.0
MM_PER_INCH = 25.4
EMU_PER_PT = 12700
SIZE_TOLERANCE_PT = 0.75

MAX_TARGET_DIM_PX = 8000
MAX_RENDER_DIM_PX = 6500
MAX_RENDER_PIXELS = 32_000_000
MAX_PAGES_PER_PDF = 500

PPTX_MIN_SIDE_PT = 72.0
PPTX_MAX_SIDE_PT = 4000.0
PPTX_MIN_LONG_SIDE_PX = 1440
PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"

SLIDE_PRESETS: dict[str, tuple[float, float]] = {
    "16:9": (960.0, 540.0),
    "4:3": (720.0, 540.0),
    "a4_landscape": (841.89, 595.28),
    "a4_portrait": (595.28, 841.89),
}

_WINDOWS_RESERVED_NAMES = {
    "CON",
    "PRN",
    "AUX",
    "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}
_FORBIDDEN_FILENAME_RE = re.compile(r'[\x00-\x1f\x7f<>:"/\\|?*]')


@dataclass(frozen=True)
class PageMeta:
    index: int
    width_pt: float
    height_pt: float
    width_mm: float
    height_mm: float
    rotation: int


@dataclass(frozen=True)
class PdfMeta:
    page_count: int
    pages: list[PageMeta]


@dataclass
class SlideOptions:
    mode: Literal["contain", "cover", "stretch"] = "contain"
    bg_mode: Literal["auto", "white", "black", "custom"] = "auto"
    bg_color: str = "#ffffff"
    dpi: int = 200
    image_format: Literal["jpeg", "png"] = "jpeg"
    jpeg_quality: int = 92
    lock_images: bool = True
    auto_trim: bool = False


def sanitize_filename(
    raw_name: str,
    default_stem: str = "document",
    ext: str = ".pdf",
) -> str:
    """Sanitize a user-supplied filename to prevent path traversal and invalid OS names."""
    norm_ext = ext.lower() if ext.startswith(".") else f".{ext.lower()}"
    base = str(raw_name or "").replace("\\", "/").split("/")[-1]
    cleaned = _FORBIDDEN_FILENAME_RE.sub("", base).strip()

    if cleaned.lower().endswith(norm_ext):
        stem = cleaned[: -len(norm_ext)]
    elif "." in cleaned:
        stem = cleaned.rsplit(".", 1)[0]
    else:
        stem = cleaned

    stem = stem.strip(". ")
    if len(stem) > 100:
        stem = stem[:100].strip(". ")

    if not stem:
        stem = default_stem
    if stem.upper() in _WINDOWS_RESERVED_NAMES:
        stem = f"_{stem}"

    return f"{stem}{norm_ext}"


def inspect_pdf(pdf_path: Path) -> PdfMeta:
    """Inspect a PDF file and return page metadata using visual post-rotation CropBox."""
    doc = None
    open_failed = False
    try:
        doc = fitz.open(pdf_path)
    except Exception:
        open_failed = True

    if open_failed or doc is None:
        # Release any SWIG/MuPDF stream handle retained on an error traceback before cleanup.
        gc.collect()
        raise ValueError("Invalid or corrupted PDF file.")

    with doc:
        if doc.needs_pass:
            raise ValueError("This PDF is password-protected. Please upload an unlocked PDF.")
        if len(doc) == 0:
            raise ValueError("The PDF file is empty (0 pages).")
        if len(doc) > MAX_PAGES_PER_PDF:
            raise ValueError(
                f"PDF exceeds the maximum allowed limit of {MAX_PAGES_PER_PDF} pages."
            )

        pages: list[PageMeta] = []
        for idx, page in enumerate(doc):
            rect = page.rect
            w_pt = float(rect.width)
            h_pt = float(rect.height)
            w_mm = round(w_pt * MM_PER_INCH / PT_PER_INCH, 1)
            h_mm = round(h_pt * MM_PER_INCH / PT_PER_INCH, 1)
            pages.append(
                PageMeta(
                    index=idx,
                    width_pt=w_pt,
                    height_pt=h_pt,
                    width_mm=w_mm,
                    height_mm=h_mm,
                    rotation=int(page.rotation),
                )
            )
        return PdfMeta(page_count=len(pages), pages=pages)


def parse_hex_color(hex_str: str) -> tuple[int, int, int]:
    """Safely parse #rrggbb or #rgb hex color string, defaulting to white."""
    if not isinstance(hex_str, str):
        return (255, 255, 255)
    cleaned = hex_str.strip().lstrip("#")
    if len(cleaned) == 3:
        cleaned = "".join(ch * 2 for ch in cleaned)
    if len(cleaned) != 6:
        return (255, 255, 255)
    try:
        return (
            int(cleaned[0:2], 16),
            int(cleaned[2:4], 16),
            int(cleaned[4:6], 16),
        )
    except ValueError:
        return (255, 255, 255)


def rgb_to_hex(rgb: tuple[int, int, int]) -> str:
    """Convert an RGB tuple to a lowercase hex color string."""
    r, g, b = (max(0, min(255, int(c))) for c in rgb)
    return f"#{r:02x}{g:02x}{b:02x}"


def rotate_clockwise(img: Image.Image, degrees: int) -> Image.Image:
    """Rotate a PIL image clockwise by multiples of 90 degrees."""
    norm = degrees % 360
    if norm == 0:
        return img
    if norm == 90:
        # PIL ROTATE_270 rotates 270 deg counter-clockwise == 90 deg clockwise
        return img.transpose(Image.Transpose.ROTATE_270)
    if norm == 180:
        return img.transpose(Image.Transpose.ROTATE_180)
    if norm == 270:
        # PIL ROTATE_90 rotates 90 deg counter-clockwise == 270 deg clockwise
        return img.transpose(Image.Transpose.ROTATE_90)
    return img.rotate(-norm, expand=True)


def detect_edge_color(img: Image.Image) -> tuple[int, int, int]:
    """Sample border pixels inset from edges and return the dominant color."""
    rgb = img if img.mode == "RGB" else img.convert("RGB")
    w, h = rgb.size
    if w <= 0 or h <= 0:
        return (255, 255, 255)

    inset_x = 2 if w > 8 else 0
    inset_y = 2 if h > 8 else 0
    span_x = max(1, w - 2 * inset_x)
    span_y = max(1, h - 2 * inset_y)
    step_x = max(1, span_x // 250)
    step_y = max(1, span_y // 250)

    pix = rgb.load()
    samples: list[tuple[int, int, int]] = []
    top_y = inset_y
    bot_y = h - 1 - inset_y
    left_x = inset_x
    right_x = w - 1 - inset_x

    for x in range(left_x, right_x + 1, step_x):
        samples.append(pix[x, top_y][:3])
        if bot_y != top_y:
            samples.append(pix[x, bot_y][:3])

    for y in range(top_y + step_y, bot_y, step_y):
        samples.append(pix[left_x, y][:3])
        if right_x != left_x:
            samples.append(pix[right_x, y][:3])

    if not samples:
        samples.append(pix[0, 0][:3])

    buckets: Counter[tuple[int, int, int]] = Counter()
    grouped: dict[tuple[int, int, int], list[tuple[int, int, int]]] = {}
    for color in samples:
        key = (color[0] // 8, color[1] // 8, color[2] // 8)
        buckets[key] += 1
        grouped.setdefault(key, []).append(color)

    modal_key = buckets.most_common(1)[0][0]
    modal_pixels = grouped[modal_key]
    count = len(modal_pixels)
    return (
        round(sum(p[0] for p in modal_pixels) / count),
        round(sum(p[1] for p in modal_pixels) / count),
        round(sum(p[2] for p in modal_pixels) / count),
    )


def auto_trim_image(img: Image.Image, tolerance: int = 14) -> Image.Image:
    """Trim uniform outer margins while protecting against over-aggressive cropping."""
    rgb = img if img.mode == "RGB" else img.convert("RGB")
    if rgb.width <= 4 or rgb.height <= 4:
        return img

    bg = detect_edge_color(rgb)
    bg_img = Image.new("RGB", rgb.size, bg)
    diff = ImageChops.difference(rgb, bg_img).convert("L")
    mask = diff.point(lambda p: 255 if p > tolerance else 0)
    bbox = mask.getbbox()
    if bbox is None:
        return img

    left, top, right, bottom = bbox
    crop_area = (right - left) * (bottom - top)
    orig_area = rgb.width * rgb.height
    if orig_area <= 0 or crop_area < 0.15 * orig_area:
        return img

    left = max(0, left - 2)
    top = max(0, top - 2)
    right = min(rgb.width, right + 2)
    bottom = min(rgb.height, bottom + 2)
    return rgb.crop((left, top, right, bottom))


def resolve_slide_size_pt(
    slide_preset: str,
    ref_w_pt: float,
    ref_h_pt: float,
) -> tuple[float, float]:
    """Resolve target PowerPoint slide dimensions (pt) from a preset or reference PDF."""
    if slide_preset in SLIDE_PRESETS:
        return SLIDE_PRESETS[slide_preset]

    w = max(float(ref_w_pt), 1.0)
    h = max(float(ref_h_pt), 1.0)

    if max(w, h) > PPTX_MAX_SIDE_PT:
        scale = PPTX_MAX_SIDE_PT / max(w, h)
        w *= scale
        h *= scale

    if min(w, h) < PPTX_MIN_SIDE_PT:
        scale = min(PPTX_MIN_SIDE_PT / min(w, h), PPTX_MAX_SIDE_PT / max(w, h))
        w *= scale
        h *= scale

    w = max(PPTX_MIN_SIDE_PT, min(PPTX_MAX_SIDE_PT, w))
    h = max(PPTX_MIN_SIDE_PT, min(PPTX_MAX_SIDE_PT, h))
    return (round(w, 2), round(h, 2))


def render_page_to_pil(
    page: fitz.Page,
    desired_w_px: int,
    desired_h_px: int,
    extra_rotation: int = 0,
) -> Image.Image:
    """Rasterize a PDF page into an RGB PIL Image with bounded supersampling."""
    rect = page.rect
    src_w = max(float(rect.width), 1.0)
    src_h = max(float(rect.height), 1.0)
    norm_rot = extra_rotation % 360

    if norm_rot in (90, 270):
        eff_w_pt, eff_h_pt = src_h, src_w
    else:
        eff_w_pt, eff_h_pt = src_w, src_h

    scale = max(desired_w_px / eff_w_pt, desired_h_px / eff_h_pt)
    if scale < 1.0:
        scale = min(1.0, scale * 1.35)

    max_dim_scale = min(MAX_RENDER_DIM_PX / src_w, MAX_RENDER_DIM_PX / src_h)
    max_area_scale = math.sqrt(MAX_RENDER_PIXELS / (src_w * src_h))
    max_allowed_scale = min(max_dim_scale, max_area_scale)

    if max_allowed_scale >= 0.05:
        scale = max(0.05, min(scale, max_allowed_scale))
    else:
        scale = max_allowed_scale

    pix = page.get_pixmap(
        matrix=fitz.Matrix(scale, scale),
        colorspace=fitz.csRGB,
        alpha=False,
    )
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    return rotate_clockwise(img, norm_rot)


def _compute_slide_canvas_px(
    slide_w_pt: float,
    slide_h_pt: float,
    dpi: int,
    preview_max_side: int | None,
) -> tuple[int, int]:
    safe_w_pt = max(slide_w_pt, 1.0)
    safe_h_pt = max(slide_h_pt, 1.0)

    if preview_max_side is not None:
        scale = max(1, preview_max_side) / max(safe_w_pt, safe_h_pt)
        return (
            max(1, round(safe_w_pt * scale)),
            max(1, round(safe_h_pt * scale)),
        )

    eff_dpi = max(72, min(400, int(dpi)))
    long_side_pt = max(safe_w_pt, safe_h_pt)
    if eff_dpi >= 150 and (long_side_pt * eff_dpi / PT_PER_INCH) < PPTX_MIN_LONG_SIDE_PX:
        eff_dpi = min(400, math.ceil(PPTX_MIN_LONG_SIDE_PX * PT_PER_INCH / long_side_pt))

    w_px = max(1, round(safe_w_pt * eff_dpi / PT_PER_INCH))
    h_px = max(1, round(safe_h_pt * eff_dpi / PT_PER_INCH))

    clamp_ratio = 1.0
    max_side = max(w_px, h_px)
    if max_side > MAX_TARGET_DIM_PX:
        clamp_ratio = min(clamp_ratio, MAX_TARGET_DIM_PX / max_side)
    area = w_px * h_px
    if area * clamp_ratio * clamp_ratio > MAX_RENDER_PIXELS:
        clamp_ratio = min(clamp_ratio, math.sqrt(MAX_RENDER_PIXELS / area))

    if clamp_ratio < 1.0:
        w_px = max(1, round(w_px * clamp_ratio))
        h_px = max(1, round(h_px * clamp_ratio))

    return (w_px, h_px)


def compose_slide_image(
    page: fitz.Page,
    slide_w_pt: float,
    slide_h_pt: float,
    options: SlideOptions,
    extra_rotation: int = 0,
    preview_max_side: int | None = None,
) -> tuple[Image.Image, tuple[int, int, int] | None]:
    """Render and compose a PDF page onto target PowerPoint slide dimensions like a photo."""
    target_w_px, target_h_px = _compute_slide_canvas_px(
        slide_w_pt, slide_h_pt, options.dpi, preview_max_side
    )

    rect = page.rect
    src_w = max(float(rect.width), 1.0)
    src_h = max(float(rect.height), 1.0)
    norm_rot = extra_rotation % 360
    eff_w_pt, eff_h_pt = (src_h, src_w) if norm_rot in (90, 270) else (src_w, src_h)

    if options.mode == "stretch":
        desired_w_px, desired_h_px = target_w_px, target_h_px
    elif options.mode == "cover":
        ratio = max(target_w_px / eff_w_pt, target_h_px / eff_h_pt)
        desired_w_px = max(1, round(eff_w_pt * ratio))
        desired_h_px = max(1, round(eff_h_pt * ratio))
    else:
        ratio = min(target_w_px / eff_w_pt, target_h_px / eff_h_pt)
        desired_w_px = max(1, round(eff_w_pt * ratio))
        desired_h_px = max(1, round(eff_h_pt * ratio))

    if options.auto_trim:
        min_dim = max(target_w_px, target_h_px)
        desired_w_px = max(desired_w_px, min_dim)
        desired_h_px = max(desired_h_px, min_dim)

    img = render_page_to_pil(page, desired_w_px, desired_h_px, extra_rotation=norm_rot)
    if options.auto_trim:
        img = auto_trim_image(img)

    detected_bg_rgb: tuple[int, int, int] | None = None
    if options.bg_mode == "auto":
        detected_bg_rgb = detect_edge_color(img)

    if options.mode == "stretch":
        if img.size == (target_w_px, target_h_px):
            return img, detected_bg_rgb
        return img.resize((target_w_px, target_h_px), Image.Resampling.LANCZOS), detected_bg_rgb

    if options.mode == "cover":
        ratio = max(target_w_px / max(img.width, 1), target_h_px / max(img.height, 1))
        new_w = max(target_w_px, round(img.width * ratio))
        new_h = max(target_h_px, round(img.height * ratio))
        resized = (
            img
            if img.size == (new_w, new_h)
            else img.resize((new_w, new_h), Image.Resampling.LANCZOS)
        )
        left = max(0, (new_w - target_w_px) // 2)
        top = max(0, (new_h - target_h_px) // 2)
        return (
            resized.crop((left, top, left + target_w_px, top + target_h_px)),
            detected_bg_rgb,
        )

    # Default: "contain"
    ratio = min(target_w_px / max(img.width, 1), target_h_px / max(img.height, 1))
    new_w = max(1, min(target_w_px, round(img.width * ratio)))
    new_h = max(1, min(target_h_px, round(img.height * ratio)))
    resized = (
        img
        if img.size == (new_w, new_h)
        else img.resize((new_w, new_h), Image.Resampling.LANCZOS)
    )

    if options.bg_mode == "auto":
        bg_rgb = detected_bg_rgb if detected_bg_rgb is not None else (255, 255, 255)
    elif options.bg_mode == "black":
        bg_rgb = (0, 0, 0)
    elif options.bg_mode == "custom":
        bg_rgb = parse_hex_color(options.bg_color)
    else:
        bg_rgb = (255, 255, 255)

    canvas = Image.new("RGB", (target_w_px, target_h_px), bg_rgb)
    paste_x = (target_w_px - new_w) // 2
    paste_y = (target_h_px - new_h) // 2
    canvas.paste(resized, (paste_x, paste_y))
    return canvas, detected_bg_rgb


def encode_image_bytes(
    img: Image.Image,
    image_format: str = "jpeg",
    jpeg_quality: int = 92,
) -> bytes:
    """Encode an RGB PIL Image to JPEG (4:4:4 subsampling=0) or lossless PNG bytes."""
    rgb = img if img.mode == "RGB" else img.convert("RGB")
    buf = io.BytesIO()
    if image_format.lower() == "png":
        rgb.save(buf, format="PNG", optimize=True)
    else:
        quality = max(60, min(100, int(jpeg_quality)))
        rgb.save(buf, format="JPEG", quality=quality, subsampling=0, optimize=True)
    return buf.getvalue()


def render_thumbnail_bytes(
    pdf_path: Path,
    page_index: int,
    max_width: int = 260,
    extra_rotation: int = 0,
) -> bytes:
    """Render a compact crisp JPEG thumbnail for a PDF page."""
    with fitz.open(pdf_path) as doc:
        if page_index < 0 or page_index >= len(doc):
            raise IndexError(f"Invalid page index: {page_index}")
        page = doc[page_index]
        rect = page.rect
        norm_rot = extra_rotation % 360
        eff_w = float(rect.height if norm_rot in (90, 270) else rect.width)
        eff_h = float(rect.width if norm_rot in (90, 270) else rect.height)
        target_h = max(1, round(max_width * eff_h / max(eff_w, 1.0)))
        img = render_page_to_pil(page, max_width, target_h, extra_rotation=norm_rot)

    max_height = max(max_width * 2, 480)
    if img.width > max_width or img.height > max_height:
        img.thumbnail((max_width, max_height), Image.Resampling.LANCZOS)
    return encode_image_bytes(img, "jpeg", 82)


def render_preview_bytes(
    pdf_path: Path,
    page_index: int,
    which: Literal["before", "after"],
    slide_w_pt: float,
    slide_h_pt: float,
    options: SlideOptions,
    extra_rotation: int = 0,
    max_side: int = 900,
) -> tuple[bytes, str | None]:
    """Render high-detail JPEG preview for Before/After slide comparison."""
    with fitz.open(pdf_path) as doc:
        if page_index < 0 or page_index >= len(doc):
            raise IndexError(f"Invalid page index: {page_index}")
        page = doc[page_index]

        if which == "before":
            rect = page.rect
            w_pt = max(float(rect.width), 1.0)
            h_pt = max(float(rect.height), 1.0)
            scale = max_side / max(w_pt, h_pt)
            des_w = max(1, round(w_pt * scale))
            des_h = max(1, round(h_pt * scale))
            img = render_page_to_pil(page, des_w, des_h, extra_rotation=0)
            if max(img.width, img.height) > max_side:
                img.thumbnail((max_side, max_side), Image.Resampling.LANCZOS)
            return encode_image_bytes(img, "jpeg", 88), None

        canvas, detected_rgb = compose_slide_image(
            page,
            slide_w_pt,
            slide_h_pt,
            options,
            extra_rotation=extra_rotation,
            preview_max_side=max_side,
        )
        detected_hex = rgb_to_hex(detected_rgb) if detected_rgb is not None else None
        return encode_image_bytes(canvas, "jpeg", 90), detected_hex


def _lock_picture_shape(picture_shape) -> None:
    """Lock slide picture geometry so annotations cannot accidentally shift the slide image."""
    nv_pic_pr = picture_shape._element.nvPicPr
    c_nv_pic_pr = nv_pic_pr.find(qn("p:cNvPicPr"))
    if c_nv_pic_pr is None:
        c_nv_pic_pr = parse_xml(
            '<p:cNvPicPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>'
        )
        nv_pic_pr.insert(1, c_nv_pic_pr)

    pic_locks = c_nv_pic_pr.find(qn("a:picLocks"))
    if pic_locks is None:
        pic_locks = parse_xml(
            '<a:picLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'
        )
        c_nv_pic_pr.append(pic_locks)

    pic_locks.set("noMove", "1")
    pic_locks.set("noResize", "1")
    pic_locks.set("noRot", "1")
    pic_locks.set("noChangeAspect", "1")


def append_pdf_to_presentation(
    src_path: Path,
    slide_w_pt: float,
    slide_h_pt: float,
    options: SlideOptions,
    prs: Presentation,
    lock_images: bool | None = None,
    page_rotations: dict[int, int] | None = None,
    progress_cb: Callable[[int, int], None] | None = None,
) -> dict[str, int]:
    """Render each page of src_path as a flat image and append as a full-bleed slide."""
    should_lock = options.lock_images if lock_images is None else lock_images
    blank_layout = prs.slide_layouts[6]

    with fitz.open(src_path) as src_doc:
        total = len(src_doc)
        for idx in range(total):
            extra_rot = (page_rotations or {}).get(idx, 0) % 360
            canvas, _ = compose_slide_image(
                src_doc[idx],
                slide_w_pt,
                slide_h_pt,
                options,
                extra_rotation=extra_rot,
            )
            img_bytes = encode_image_bytes(
                canvas,
                options.image_format,
                options.jpeg_quality,
            )
            slide = prs.slides.add_slide(blank_layout)
            pic = slide.shapes.add_picture(
                io.BytesIO(img_bytes),
                0,
                0,
                width=prs.slide_width,
                height=prs.slide_height,
            )
            if should_lock:
                _lock_picture_shape(pic)

            if progress_cb is not None:
                progress_cb(idx + 1, total)

    return {
        "total_pages": total,
        "converted_slides": total,
    }


def _deduplicate_pptx_name(original_name: str, used_names: set[str]) -> str:
    safe_name = sanitize_filename(original_name, default_stem="presentation", ext=".pptx")
    stem = safe_name[:-5]
    candidate = f"{stem}.pptx"
    counter = 2
    while candidate.lower() in used_names:
        candidate = f"{stem}_{counter}.pptx"
        counter += 1
    used_names.add(candidate.lower())
    return candidate


def process_pptx_batch(
    file_entries: list[dict],
    ref_w_pt: float,
    ref_h_pt: float,
    slide_preset: Literal["match_pdf", "16:9", "4:3", "a4_landscape", "a4_portrait"],
    options: SlideOptions,
    output_mode: Literal["merged", "separate"],
    output_dir: Path,
    progress_cb: Callable[[int, int, str], None] | None = None,
) -> dict:
    """Convert one or more PDF files into flat visual PowerPoint (.pptx) presentations."""
    if not file_entries:
        raise ValueError("No PDF files found to convert.")

    output_dir.mkdir(parents=True, exist_ok=True)
    slide_w_pt, slide_h_pt = resolve_slide_size_pt(slide_preset, ref_w_pt, ref_h_pt)
    slide_w_emu = Emu(round(slide_w_pt * EMU_PER_PT))
    slide_h_emu = Emu(round(slide_h_pt * EMU_PER_PT))
    slide_width_mm = round(slide_w_pt * MM_PER_INCH / PT_PER_INCH, 1)
    slide_height_mm = round(slide_h_pt * MM_PER_INCH / PT_PER_INCH, 1)

    total_pages = 0
    for entry in file_entries:
        if "page_count" in entry:
            total_pages += int(entry["page_count"])
        else:
            with fitz.open(entry["path"]) as doc:
                total_pages += len(doc)

    total_slides = 0
    done_before_file = 0

    if len(file_entries) == 1 or output_mode == "merged":
        safe_first = sanitize_filename(
            str(file_entries[0]["name"]), default_stem="presentation", ext=".pdf"
        )
        first_stem = safe_first[:-4]
        download_name = (
            f"{first_stem}.pptx"
            if len(file_entries) == 1
            else f"{first_stem}_presentation.pptx"
        )
        out_path = output_dir / f"out_{uuid.uuid4().hex}.pptx"

        prs = Presentation()
        prs.slide_width = slide_w_emu
        prs.slide_height = slide_h_emu

        for entry in file_entries:
            fname = sanitize_filename(str(entry["name"]))

            def _cb(done_in_file: int, _file_total: int, name: str = fname, base: int = done_before_file) -> None:
                if progress_cb is not None:
                    progress_cb(base + done_in_file, total_pages, name)

            stats = append_pdf_to_presentation(
                Path(entry["path"]),
                slide_w_pt,
                slide_h_pt,
                options,
                prs,
                page_rotations=entry.get("rotations"),
                progress_cb=_cb,
            )
            total_slides += stats["converted_slides"]
            done_before_file += stats["total_pages"]

        prs.save(str(out_path))
        return {
            "output_path": out_path,
            "download_name": download_name,
            "media_type": PPTX_MIME,
            "stats": {
                "file_count": len(file_entries),
                "total_pages": total_pages,
                "converted_slides": total_slides,
                "slide_width_mm": slide_width_mm,
                "slide_height_mm": slide_height_mm,
            },
        }

    # Multiple PDFs -> separate .pptx files packaged in a ZIP
    tmp_pptx_dir = output_dir / "pptx"
    tmp_pptx_dir.mkdir(parents=True, exist_ok=True)
    zip_name = "powerpoint_presentations.zip"
    zip_path = output_dir / f"out_{uuid.uuid4().hex}.zip"
    used_names: set[str] = set()

    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for entry in file_entries:
            fname = sanitize_filename(str(entry["name"]))
            arcname = _deduplicate_pptx_name(fname, used_names)
            single_out = tmp_pptx_dir / f"item_{uuid.uuid4().hex}.pptx"

            def _cb(done_in_file: int, _file_total: int, name: str = fname, base: int = done_before_file) -> None:
                if progress_cb is not None:
                    progress_cb(base + done_in_file, total_pages, name)

            prs = Presentation()
            prs.slide_width = slide_w_emu
            prs.slide_height = slide_h_emu

            stats = append_pdf_to_presentation(
                Path(entry["path"]),
                slide_w_pt,
                slide_h_pt,
                options,
                prs,
                page_rotations=entry.get("rotations"),
                progress_cb=_cb,
            )
            prs.save(str(single_out))
            zf.write(single_out, arcname=arcname)
            single_out.unlink(missing_ok=True)

            total_slides += stats["converted_slides"]
            done_before_file += stats["total_pages"]

    return {
        "output_path": zip_path,
        "download_name": zip_name,
        "media_type": "application/zip",
        "stats": {
            "file_count": len(file_entries),
            "total_pages": total_pages,
            "converted_slides": total_slides,
            "slide_width_mm": slide_width_mm,
            "slide_height_mm": slide_height_mm,
        },
    }
