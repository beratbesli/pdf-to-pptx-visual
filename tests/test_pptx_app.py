from __future__ import annotations

import io
from pathlib import Path
import time
import zipfile

from fastapi.testclient import TestClient
from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn
import pymupdf as fitz
import pytest

from pptx_engine import (
    EMU_PER_PT,
    PPTX_MIME,
    SlideOptions,
    append_pdf_to_presentation,
    inspect_pdf,
    process_pptx_batch,
    resolve_slide_size_pt,
    sanitize_filename,
)
from server import app


def _hex_to_rgb01(hex_color: str) -> tuple[float, float, float]:
    h = hex_color.lstrip("#")
    return (
        int(h[0:2], 16) / 255.0,
        int(h[2:4], 16) / 255.0,
        int(h[4:6], 16) / 255.0,
    )


def _create_mixed_backgrounds_pdf(path: Path) -> None:
    doc = fitz.open()

    # Page 1: 600x800 cream background
    p1 = doc.new_page(width=600, height=800)
    p1.draw_rect(p1.rect, color=None, fill=_hex_to_rgb01("#fdf8e8"))
    p1.insert_text((80, 120), "Sayfa 1 Referans", fontsize=24, color=(0.1, 0.1, 0.1))

    # Page 2: 300x400 dark navy (#18243a) background with centered text
    p2 = doc.new_page(width=300, height=400)
    p2.draw_rect(p2.rect, color=None, fill=_hex_to_rgb01("#18243a"))
    p2.insert_text((70, 200), "Koyu Arka Plan", fontsize=18, color=(1.0, 1.0, 1.0))

    # Page 3: 900x600 warm beige (#f3ead8) landscape background
    p3 = doc.new_page(width=900, height=600)
    p3.draw_rect(p3.rect, color=None, fill=_hex_to_rgb01("#f3ead8"))
    p3.insert_text((280, 300), "Yatay Sicak Bej", fontsize=26, color=(0.15, 0.1, 0.05))

    doc.save(str(path))
    doc.close()


def _create_simple_pdf(path: Path, pages: list[tuple[float, float, str]]) -> None:
    doc = fitz.open()
    for idx, (w, h, bg_hex) in enumerate(pages):
        page = doc.new_page(width=w, height=h)
        page.draw_rect(page.rect, color=None, fill=_hex_to_rgb01(bg_hex))
        page.insert_text((w * 0.25, h * 0.5), f"Page {idx + 1}", fontsize=20, color=(0, 0, 0))
    doc.save(str(path))
    doc.close()


def test_resolve_slide_size_pt() -> None:
    assert resolve_slide_size_pt("16:9", 600.0, 800.0) == (960.0, 540.0)
    assert resolve_slide_size_pt("4:3", 600.0, 800.0) == (720.0, 540.0)
    assert resolve_slide_size_pt("a4_landscape", 600.0, 800.0) == (841.89, 595.28)
    assert resolve_slide_size_pt("a4_portrait", 600.0, 800.0) == (595.28, 841.89)
    assert resolve_slide_size_pt("match_pdf", 600.0, 800.0) == (600.0, 800.0)

    w_big, h_big = resolve_slide_size_pt("match_pdf", 5000.0, 2500.0)
    assert w_big <= 4000.0 and h_big <= 4000.0
    assert abs(w_big / h_big - 2.0) <= 0.01

    w_small, h_small = resolve_slide_size_pt("match_pdf", 36.0, 54.0)
    assert w_small >= 72.0 and h_small >= 72.0


def test_inspect_pdf_rotate_metadata_and_corrupt_cleanup(tmp_path: Path) -> None:
    rot_pdf = tmp_path / "rot90.pdf"
    doc = fitz.open()
    p = doc.new_page(width=600, height=800)
    p.set_rotation(90)
    doc.save(str(rot_pdf))
    doc.close()

    meta = inspect_pdf(rot_pdf)
    assert meta.page_count == 1
    assert meta.pages[0].rotation == 90
    assert abs(meta.pages[0].width_pt - 800.0) <= 0.1
    assert abs(meta.pages[0].height_pt - 600.0) <= 0.1

    corrupt = tmp_path / "corrupt.pdf"
    corrupt.write_bytes(b"%PDF-1.4\n%%EOF\nbroken")
    with pytest.raises(ValueError):
        inspect_pdf(corrupt)
    corrupt.unlink()


def test_mixed_backgrounds_16_9_and_image_locking(tmp_path: Path) -> None:
    src = tmp_path / "mixed_slides.pdf"
    _create_mixed_backgrounds_pdf(src)
    entries = [{"path": src, "name": src.name, "page_count": 3, "rotations": {}}]

    # 1. lock_images=True with 16:9 preset
    res_locked = process_pptx_batch(
        file_entries=entries,
        ref_w_pt=600.0,
        ref_h_pt=800.0,
        slide_preset="16:9",
        options=SlideOptions(mode="contain", bg_mode="auto", dpi=150, lock_images=True),
        output_mode="merged",
        output_dir=tmp_path / "pptx_locked",
    )
    assert res_locked["media_type"] == PPTX_MIME
    assert res_locked["stats"]["converted_slides"] == 3

    prs = Presentation(str(res_locked["output_path"]))
    assert len(prs.slides) == 3
    assert prs.slide_width == 960 * EMU_PER_PT
    assert prs.slide_height == 540 * EMU_PER_PT

    for slide in prs.slides:
        assert not any(sh.has_text_frame for sh in slide.shapes)
        assert len(slide.shapes) == 1
        pic = slide.shapes[0]
        assert pic.width == prs.slide_width
        assert pic.height == prs.slide_height
        c_nv_pic_pr = pic._element.nvPicPr.find(qn("p:cNvPicPr"))
        assert c_nv_pic_pr is not None
        pic_locks = c_nv_pic_pr.find(qn("a:picLocks"))
        assert pic_locks is not None
        assert pic_locks.get("noMove") == "1"
        assert pic_locks.get("noResize") == "1"

    # Slide 2 (index 1): dark navy (#18243a -> 24, 36, 58) intact
    img_slide_2 = Image.open(io.BytesIO(prs.slides[1].shapes[0].image.blob)).convert("RGB")
    px2 = img_slide_2.getpixel((15, 15))
    assert max(abs(px2[0] - 24), abs(px2[1] - 36), abs(px2[2] - 58)) < 12

    # Slide 3 (index 2): warm beige #f3ead8 (243, 234, 216) fills 16:9 side margins
    img_slide_3 = Image.open(io.BytesIO(prs.slides[2].shapes[0].image.blob)).convert("RGB")
    left_px = img_slide_3.getpixel((12, img_slide_3.height // 2))
    right_px = img_slide_3.getpixel((img_slide_3.width - 12, img_slide_3.height // 2))
    for px in (left_px, right_px):
        assert max(abs(px[0] - 243), abs(px[1] - 234), abs(px[2] - 216)) < 12

    # 2. lock_images=False does not set noMove
    res_unlocked = process_pptx_batch(
        file_entries=entries,
        ref_w_pt=600.0,
        ref_h_pt=800.0,
        slide_preset="match_pdf",
        options=SlideOptions(mode="contain", bg_mode="auto", dpi=150, lock_images=False),
        output_mode="merged",
        output_dir=tmp_path / "pptx_unlocked",
    )
    prs_u = Presentation(str(res_unlocked["output_path"]))
    c_nv_u = prs_u.slides[0].shapes[0]._element.nvPicPr.find(qn("p:cNvPicPr"))
    pic_locks_u = c_nv_u.find(qn("a:picLocks")) if c_nv_u is not None else None
    assert pic_locks_u is None or pic_locks_u.get("noMove") != "1"


def test_cover_stretch_auto_trim_and_clockwise_rotation(tmp_path: Path) -> None:
    # 1. Cover and stretch full-bleed (no white padding bars)
    red_pdf = tmp_path / "red.pdf"
    _create_simple_pdf(red_pdf, [(900, 600, "#cc2222")])
    for mode in ("cover", "stretch"):
        prs = Presentation()
        prs.slide_width = int(600 * EMU_PER_PT)
        prs.slide_height = int(800 * EMU_PER_PT)
        append_pdf_to_presentation(
            red_pdf,
            600.0,
            800.0,
            SlideOptions(mode=mode, bg_mode="white", dpi=150),
            prs,
        )
        img = Image.open(io.BytesIO(prs.slides[0].shapes[0].image.blob)).convert("RGB")
        for px in (img.getpixel((img.width // 2, 10)), img.getpixel((img.width // 2, img.height - 10))):
            assert px[0] > 180 and px[1] < 60 and px[2] < 60

    # 2. auto_trim expands centered dark blue box closer to horizontal edge
    margin_pdf = tmp_path / "margin.pdf"
    doc = fitz.open()
    page = doc.new_page(width=600, height=800)
    page.draw_rect(page.rect, color=None, fill=(1.0, 1.0, 1.0))
    page.draw_rect(fitz.Rect(150, 200, 450, 600), color=None, fill=(0.08, 0.2, 0.65))
    doc.save(str(margin_pdf))
    doc.close()

    prs_trim = Presentation()
    prs_trim.slide_width = int(600 * EMU_PER_PT)
    prs_trim.slide_height = int(800 * EMU_PER_PT)
    append_pdf_to_presentation(
        margin_pdf,
        600.0,
        800.0,
        SlideOptions(mode="contain", bg_mode="white", dpi=150, auto_trim=True),
        prs_trim,
    )
    trim_img = Image.open(io.BytesIO(prs_trim.slides[0].shapes[0].image.blob)).convert("RGB")
    edge_px = trim_img.getpixel((25, trim_img.height // 2))
    assert edge_px[2] > 120 and edge_px[0] < 60

    # 3. extra_rotation=90 clockwise turns top-red / bottom-blue into left-blue / right-red
    split_pdf = tmp_path / "split.pdf"
    doc = fitz.open()
    p = doc.new_page(width=600, height=800)
    p.draw_rect(fitz.Rect(0, 0, 600, 400), color=None, fill=(1.0, 0.0, 0.0))
    p.draw_rect(fitz.Rect(0, 400, 600, 800), color=None, fill=(0.0, 0.0, 1.0))
    doc.save(str(split_pdf))
    doc.close()

    prs_rot = Presentation()
    prs_rot.slide_width = int(800 * EMU_PER_PT)
    prs_rot.slide_height = int(600 * EMU_PER_PT)
    append_pdf_to_presentation(
        split_pdf,
        800.0,
        600.0,
        SlideOptions(mode="stretch", dpi=150),
        prs_rot,
        page_rotations={0: 90},
    )
    rot_img = Image.open(io.BytesIO(prs_rot.slides[0].shapes[0].image.blob)).convert("RGB")
    left_px = rot_img.getpixel((rot_img.width // 6, rot_img.height // 2))
    right_px = rot_img.getpixel((rot_img.width * 5 // 6, rot_img.height // 2))
    assert left_px[2] > 200 and left_px[0] < 40
    assert right_px[0] > 200 and right_px[2] < 40


def test_international_filenames_merged_and_separate_zip(tmp_path: Path) -> None:
    pdf1 = tmp_path / "ders_notları_şğü.pdf"
    pdf2 = tmp_path / "ikinci_ödev_çğı.pdf"
    _create_simple_pdf(pdf1, [(500, 700, "#ffffff"), (400, 600, "#e2e8f0")])
    _create_simple_pdf(pdf2, [(800, 600, "#1e293b")])

    entries = [
        {"path": pdf1, "name": pdf1.name, "page_count": 2, "rotations": {}},
        {"path": pdf2, "name": pdf2.name, "page_count": 1, "rotations": {}},
    ]

    merged_res = process_pptx_batch(
        file_entries=entries,
        ref_w_pt=500.0,
        ref_h_pt=700.0,
        slide_preset="16:9",
        options=SlideOptions(dpi=150),
        output_mode="merged",
        output_dir=tmp_path / "pptx_merged",
    )
    assert merged_res["media_type"] == PPTX_MIME
    assert merged_res["download_name"] == "ders_notları_şğü_presentation.pptx"
    assert len(Presentation(str(merged_res["output_path"])).slides) == 3

    zip_res = process_pptx_batch(
        file_entries=entries,
        ref_w_pt=500.0,
        ref_h_pt=700.0,
        slide_preset="4:3",
        options=SlideOptions(dpi=150),
        output_mode="separate",
        output_dir=tmp_path / "pptx_zip",
    )
    assert zip_res["media_type"] == "application/zip"
    assert zip_res["download_name"] == "powerpoint_presentations.zip"
    with zipfile.ZipFile(zip_res["output_path"], "r") as zf:
        names = zf.namelist()
        assert names == ["ders_notları_şğü.pptx", "ikinci_ödev_çğı.pptx"]
        assert len(Presentation(io.BytesIO(zf.read(names[0]))).slides) == 2
        assert len(Presentation(io.BytesIO(zf.read(names[1]))).slides) == 1


def test_api_end_to_end_workflow(tmp_path: Path) -> None:
    pdf_a = tmp_path / "sunum_şğü.pdf"
    pdf_b = tmp_path / "ek_çöı.pdf"
    _create_mixed_backgrounds_pdf(pdf_a)
    _create_simple_pdf(pdf_b, [(450, 650, "#123456")])

    with TestClient(app) as client:
        home = client.get("/")
        assert home.status_code == 200
        assert "PDF to PowerPoint (.pptx)" in home.text

        sid = client.post("/api/sessions").json()["session_id"]

        # Reject invalid and corrupt PDFs cleanly
        bad = client.post(
            f"/api/sessions/{sid}/files",
            files=[("files", ("bad.pdf", b"not a pdf", "application/pdf"))],
        )
        assert bad.status_code == 400
        corrupt = client.post(
            f"/api/sessions/{sid}/files",
            files=[("files", ("corrupt.pdf", b"%PDF-1.4\n%%EOF\ngarbage", "application/pdf"))],
        )
        assert corrupt.status_code == 400

        up = client.post(
            f"/api/sessions/{sid}/files",
            files=[
                ("files", (pdf_a.name, pdf_a.read_bytes(), "application/pdf")),
                ("files", (pdf_b.name, pdf_b.read_bytes(), "application/pdf")),
            ],
        )
        assert up.status_code == 200
        state = up.json()
        assert state["counts"]["file_count"] == 2
        assert state["counts"]["total_pages"] == 4
        fid_a = state["files"][0]["file_id"]
        fid_b = state["files"][1]["file_id"]

        # Thumb & Preview with 16:9 slide_preset
        thumb = client.get(f"/api/sessions/{sid}/files/{fid_a}/pages/0/thumb")
        assert thumb.status_code == 200
        assert thumb.headers["content-type"].startswith("image/jpeg")

        prev = client.get(
            f"/api/sessions/{sid}/files/{fid_a}/pages/2/preview"
            "?which=after&mode=contain&bg_mode=auto&slide_preset=16:9"
        )
        assert prev.status_code == 200
        assert prev.headers["X-Target-Width-Mm"] == "338.7"
        assert prev.headers["X-Target-Height-Mm"] == "190.5"
        assert "X-Detected-Bg" in prev.headers

        # Rotate, Reorder, Reference
        rot = client.put(
            f"/api/sessions/{sid}/files/{fid_b}/pages/0/rotate",
            json={"delta": 90},
        )
        assert rot.status_code == 200
        assert rot.json()["files"][1]["pages"][0]["user_rotation"] == 90

        reord = client.put(
            f"/api/sessions/{sid}/reorder",
            json={"file_ids": [fid_b, fid_a], "sync_reference_to_first": True},
        )
        assert reord.status_code == 200
        assert reord.json()["reference"] == {"file_id": fid_b, "page_index": 0}

        ref = client.put(
            f"/api/sessions/{sid}/reference",
            json={"file_id": fid_a, "page_index": 0},
        )
        assert ref.status_code == 200
        assert ref.json()["reference"] == {"file_id": fid_a, "page_index": 0}

        # Convert to PowerPoint
        conv = client.post(
            f"/api/sessions/{sid}/convert",
            json={
                "slide_preset": "16:9",
                "mode": "contain",
                "bg_mode": "auto",
                "dpi": 150,
                "image_format": "jpeg",
                "lock_images": True,
                "output_mode": "merged",
            },
        )
        assert conv.status_code == 200
        job_id = conv.json()["job_id"]

        job_data = None
        for _ in range(80):
            jr = client.get(f"/api/jobs/{job_id}")
            assert jr.status_code == 200
            job_data = jr.json()
            if job_data["status"] in ("completed", "error"):
                break
            time.sleep(0.05)

        assert job_data is not None
        assert job_data["status"] == "completed"
        assert job_data["percent"] == 100
        assert job_data["stats"]["converted_slides"] == 4

        dl = client.get(f"/api/jobs/{job_id}/download")
        assert dl.status_code == 200
        assert "filename*=UTF-8''" in dl.headers["content-disposition"]
        assert dl.headers["content-type"] == PPTX_MIME

        prs = Presentation(io.BytesIO(dl.content))
        assert len(prs.slides) == 4
        assert prs.slide_width == 960 * EMU_PER_PT
        assert prs.slide_height == 540 * EMU_PER_PT


def test_security_protections_and_filename_sanitization() -> None:
    assert sanitize_filename("../../evil.pdf") == "evil.pdf"
    assert sanitize_filename("..\\..\\evil.pdf") == "evil.pdf"
    assert sanitize_filename("CON.pdf") == "_CON.pdf"
    assert sanitize_filename("bad:name*.pdf") == "badname.pdf"
    assert (
        sanitize_filename("LPT1.pptx", default_stem="presentation", ext=".pptx")
        == "_LPT1.pptx"
    )

    with TestClient(app) as client:
        home = client.get("/")
        assert home.status_code == 200
        assert home.headers["X-Content-Type-Options"] == "nosniff"
        assert home.headers["X-Frame-Options"] == "DENY"
        assert home.headers["Referrer-Policy"] == "no-referrer"
        assert "default-src 'self'" in home.headers["Content-Security-Policy"]

        # DNS rebinding rejection
        bad_host = client.get("/", headers={"Host": "evil.com:8766"})
        assert bad_host.status_code == 403

        # Cross-origin CSRF rejection on mutating methods
        bad_origin = client.post("/api/sessions", headers={"Origin": "https://evil.com"})
        assert bad_origin.status_code == 403

        # Invalid hex IDs rejected cleanly
        assert client.get("/api/sessions/not-a-hex-id").status_code in (400, 404)
        assert client.get("/api/jobs/invalid_job_id").status_code in (400, 404)
