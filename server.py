from __future__ import annotations

from contextlib import asynccontextmanager
import logging
from pathlib import Path
import re
import shutil
import sys
import tempfile
import threading
import time
from typing import Literal
import unicodedata
import urllib.parse
import uuid

from fastapi import FastAPI, File, HTTPException, Query, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

from pptx_engine import (
    MM_PER_INCH,
    PT_PER_INCH,
    SIZE_TOLERANCE_PT,
    PdfMeta,
    SlideOptions,
    inspect_pdf,
    process_pptx_batch,
    render_preview_bytes,
    render_thumbnail_bytes,
    resolve_slide_size_pt,
    sanitize_filename,
)

logger = logging.getLogger(__name__)

BASE_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
STATIC_DIR = BASE_DIR / "static"
SESSION_ROOT = Path(tempfile.gettempdir()) / "pdf2pptx_sessions"

MAX_FILE_SIZE_BYTES = 150 * 1024 * 1024
MAX_SESSION_TOTAL_BYTES = 500 * 1024 * 1024
MAX_FILES_PER_SESSION = 50
MAX_ACTIVE_SESSIONS = 30
MAX_JOBS = 100
UPLOAD_CHUNK_BYTES = 1024 * 1024

HEX_ID_RE = re.compile(r"^[0-9a-f]{8,32}$")
_ALLOWED_HOSTS = {"127.0.0.1", "localhost", "[::1]", "testserver"}
_ALLOWED_ORIGINS = {"127.0.0.1", "localhost", "::1"}
_MUTATING_METHODS = {"POST", "PUT", "DELETE", "PATCH"}

STATE_LOCK = threading.RLock()
SESSIONS: dict[str, dict] = {}
JOBS: dict[str, dict] = {}
OWNED_SESSION_DIRS: set[Path] = set()

_TR_ASCII_MAP = str.maketrans(
    {
        "ğ": "g",
        "Ğ": "G",
        "ü": "u",
        "Ü": "U",
        "ş": "s",
        "Ş": "S",
        "ı": "i",
        "İ": "I",
        "ö": "o",
        "Ö": "O",
        "ç": "c",
        "Ç": "C",
    }
)


def _cleanup_stale_sessions(max_age_seconds: int = 7200) -> None:
    if not SESSION_ROOT.exists():
        return
    now = time.time()
    for child in SESSION_ROOT.iterdir():
        if child.is_dir():
            try:
                if now - child.stat().st_mtime > max_age_seconds:
                    shutil.rmtree(child, ignore_errors=True)
            except OSError:
                pass


@asynccontextmanager
async def lifespan(_app: FastAPI):
    SESSION_ROOT.mkdir(parents=True, exist_ok=True)
    _cleanup_stale_sessions()
    yield
    with STATE_LOCK:
        dirs = list(OWNED_SESSION_DIRS)
        OWNED_SESSION_DIRS.clear()
    for d in dirs:
        shutil.rmtree(d, ignore_errors=True)


app = FastAPI(title="PDF to PowerPoint Visual Converter", lifespan=lifespan)
if STATIC_DIR.exists():
    app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


def _attach_security_headers(response: Response) -> Response:
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["X-Frame-Options"] = "DENY"
    response.headers["Referrer-Policy"] = "no-referrer"
    response.headers["Content-Security-Policy"] = (
        "default-src 'self'; img-src 'self' blob: data:; "
        "style-src 'self' 'unsafe-inline'; script-src 'self'; "
        "frame-ancestors 'none'; base-uri 'self'; form-action 'self'"
    )
    return response


@app.middleware("http")
async def security_middleware(request: Request, call_next) -> Response:
    raw_host = request.headers.get("host", "").strip().lower()
    if raw_host.startswith("["):
        end_bracket = raw_host.find("]")
        host_only = raw_host[: end_bracket + 1] if end_bracket != -1 else raw_host
    else:
        host_only = raw_host.split(":", 1)[0]

    if host_only not in _ALLOWED_HOSTS:
        return _attach_security_headers(
            JSONResponse(status_code=403, content={"detail": "Forbidden host header."})
        )

    if request.method in _MUTATING_METHODS:
        origin = request.headers.get("origin")
        if origin is not None:
            parsed = urllib.parse.urlparse(origin)
            origin_host = (parsed.hostname or "").lower()
            if origin_host not in _ALLOWED_ORIGINS:
                return _attach_security_headers(
                    JSONResponse(
                        status_code=403,
                        content={"detail": "Forbidden cross-origin request."},
                    )
                )

    response = await call_next(request)
    return _attach_security_headers(response)


class ReorderRequest(BaseModel):
    file_ids: list[str]
    sync_reference_to_first: bool = True


class ReferenceRequest(BaseModel):
    file_id: str
    page_index: int = Field(default=0, ge=0)


class RotateRequest(BaseModel):
    delta: int | None = None
    rotation: int | None = None


class ConvertRequest(BaseModel):
    slide_preset: Literal["match_pdf", "16:9", "4:3", "a4_landscape", "a4_portrait"] = "match_pdf"
    mode: Literal["contain", "cover", "stretch"] = "contain"
    bg_mode: Literal["auto", "white", "black", "custom"] = "auto"
    bg_color: str = "#ffffff"
    dpi: int = Field(default=200, ge=72, le=400)
    image_format: Literal["jpeg", "png"] = "jpeg"
    jpeg_quality: int = Field(default=92, ge=60, le=100)
    lock_images: bool = True
    auto_trim: bool = False
    output_mode: Literal["merged", "separate"] = "merged"


def build_content_disposition(filename: str) -> str:
    """Build RFC 5987 Content-Disposition header safe for international filenames."""
    clean_name = filename.replace("\r", "").replace("\n", "").replace('"', "_")
    translit = clean_name.translate(_TR_ASCII_MAP)
    normalized = (
        unicodedata.normalize("NFKD", translit).encode("ascii", "ignore").decode("ascii")
    )
    ascii_fallback = "".join(
        ch if 32 <= ord(ch) < 127 and ch not in {'"', "\\", ";"} else "_"
        for ch in normalized
    ).strip()
    if not ascii_fallback:
        ascii_fallback = "presentation.pptx"
    encoded_utf8 = urllib.parse.quote(clean_name, safe="")
    return f'attachment; filename="{ascii_fallback}"; filename*=UTF-8\'\'{encoded_utf8}'


def _validate_hex_id(value: str, label: str = "ID") -> str:
    if not HEX_ID_RE.fullmatch(value):
        raise HTTPException(status_code=400, detail=f"Invalid {label} format.")
    return value


def _get_session(session_id: str) -> dict:
    _validate_hex_id(session_id, "session ID")
    session = SESSIONS.get(session_id)
    if session is None:
        raise HTTPException(status_code=404, detail="Session not found or expired.")
    return session


def _find_file(session: dict, file_id: str) -> dict:
    _validate_hex_id(file_id, "file ID")
    for entry in session["files"]:
        if entry["file_id"] == file_id:
            return entry
    raise HTTPException(status_code=404, detail="PDF file not found.")


def get_effective_target(session: dict) -> tuple[float, float] | None:
    """Return reference page (width_pt, height_pt), accounting for user rotation."""
    ref = session.get("reference")
    if ref is None:
        return None

    for entry in session["files"]:
        if entry["file_id"] == ref["file_id"]:
            idx = int(ref["page_index"])
            meta: PdfMeta = entry["meta"]
            if 0 <= idx < meta.page_count:
                page = meta.pages[idx]
                rot = entry["rotations"].get(idx, 0) % 360
                if rot in (90, 270):
                    return (page.height_pt, page.width_pt)
                return (page.width_pt, page.height_pt)
    return None


def _orientation_label(width_pt: float, height_pt: float) -> str:
    if abs(width_pt - height_pt) <= 1.0:
        return "Square"
    return "Landscape" if width_pt > height_pt else "Portrait"


def serialize_session(session: dict) -> dict:
    """Serialize session state with per-page metrics and summary counts."""
    target = get_effective_target(session)
    ref = session.get("reference")

    target_size = None
    if target is not None:
        tw_pt, th_pt = target
        target_size = {
            "width_pt": round(tw_pt, 2),
            "height_pt": round(th_pt, 2),
            "width_mm": round(tw_pt * MM_PER_INCH / PT_PER_INCH, 1),
            "height_mm": round(th_pt * MM_PER_INCH / PT_PER_INCH, 1),
            "orientation": _orientation_label(tw_pt, th_pt),
        }

    total_pages = 0
    matching_pages = 0
    serialized_files: list[dict] = []

    for order_idx, entry in enumerate(session["files"]):
        meta: PdfMeta = entry["meta"]
        rotations: dict[int, int] = entry["rotations"]
        pages_out: list[dict] = []

        for page in meta.pages:
            total_pages += 1
            user_rot = rotations.get(page.index, 0) % 360
            eff_w_pt, eff_h_pt = (
                (page.height_pt, page.width_pt)
                if user_rot in (90, 270)
                else (page.width_pt, page.height_pt)
            )
            eff_w_mm = round(eff_w_pt * MM_PER_INCH / PT_PER_INCH, 1)
            eff_h_mm = round(eff_h_pt * MM_PER_INCH / PT_PER_INCH, 1)

            is_ref = (
                ref is not None
                and ref["file_id"] == entry["file_id"]
                and int(ref["page_index"]) == page.index
            )

            if target is not None:
                dim_match = (
                    abs(eff_w_pt - target[0]) <= SIZE_TOLERANCE_PT
                    and abs(eff_h_pt - target[1]) <= SIZE_TOLERANCE_PT
                )
                matches_target = dim_match and user_rot == 0
                scale_ratio = round(
                    min(
                        target[0] / max(eff_w_pt, 1.0),
                        target[1] / max(eff_h_pt, 1.0),
                    ),
                    3,
                )
            else:
                dim_match = True
                matches_target = True
                scale_ratio = 1.0

            if matches_target:
                matching_pages += 1

            pages_out.append(
                {
                    "index": page.index,
                    "width_pt": round(eff_w_pt, 2),
                    "height_pt": round(eff_h_pt, 2),
                    "width_mm": eff_w_mm,
                    "height_mm": eff_h_mm,
                    "pdf_rotation": page.rotation,
                    "user_rotation": user_rot,
                    "matches_target": matches_target,
                    "dimensions_match": dim_match,
                    "scale_ratio": scale_ratio,
                    "is_reference": is_ref,
                }
            )

        serialized_files.append(
            {
                "file_id": entry["file_id"],
                "name": entry["name"],
                "order": order_idx,
                "page_count": meta.page_count,
                "rotations": {str(k): v for k, v in rotations.items() if v % 360 != 0},
                "pages": pages_out,
            }
        )

    return {
        "session_id": session["session_id"],
        "files": serialized_files,
        "reference": ref,
        "target_size": target_size,
        "counts": {
            "file_count": len(serialized_files),
            "total_pages": total_pages,
            "matching_pages": matching_pages,
            "to_resize_pages": total_pages - matching_pages,
        },
    }


@app.get("/")
def serve_index() -> FileResponse:
    index_path = STATIC_DIR / "index.html"
    if not index_path.exists():
        raise HTTPException(status_code=404, detail="Interface file not found.")
    return FileResponse(index_path, headers={"Cache-Control": "no-cache"})


@app.post("/api/sessions")
def create_session() -> dict[str, str]:
    session_id = uuid.uuid4().hex
    session_dir = SESSION_ROOT / session_id
    (session_dir / "uploads").mkdir(parents=True, exist_ok=True)
    (session_dir / "thumbs").mkdir(parents=True, exist_ok=True)
    (session_dir / "outputs").mkdir(parents=True, exist_ok=True)

    evicted_dirs: list[Path] = []
    with STATE_LOCK:
        while len(SESSIONS) >= MAX_ACTIVE_SESSIONS:
            oldest_sid = next(iter(SESSIONS))
            old_sess = SESSIONS.pop(oldest_sid)
            old_dir = old_sess.get("dir")
            if isinstance(old_dir, Path):
                OWNED_SESSION_DIRS.discard(old_dir)
                evicted_dirs.append(old_dir)

        SESSIONS[session_id] = {
            "session_id": session_id,
            "dir": session_dir,
            "files": [],
            "reference": None,
            "total_bytes": 0,
        }
        OWNED_SESSION_DIRS.add(session_dir)

    for d in evicted_dirs:
        shutil.rmtree(d, ignore_errors=True)

    return {"session_id": session_id}


@app.get("/api/sessions/{session_id}")
def get_session(session_id: str) -> dict:
    with STATE_LOCK:
        session = _get_session(session_id)
        return serialize_session(session)


@app.post("/api/sessions/{session_id}/files")
async def upload_files(session_id: str, files: list[UploadFile] = File(...)) -> dict:
    if not files:
        raise HTTPException(status_code=400, detail="Please select at least one PDF file.")

    with STATE_LOCK:
        session = _get_session(session_id)
        if len(session["files"]) + len(files) > MAX_FILES_PER_SESSION:
            raise HTTPException(
                status_code=400,
                detail=f"Maximum {MAX_FILES_PER_SESSION} PDF files allowed per session.",
            )
        uploads_dir: Path = session["dir"] / "uploads"
        running_session_bytes = int(session.get("total_bytes", 0))

    added_entries: list[dict] = []
    temp_paths: list[Path] = []
    batch_bytes = 0

    try:
        for upload in files:
            safe_name = sanitize_filename(upload.filename or "document.pdf")
            file_id = uuid.uuid4().hex[:12]
            dest_path = uploads_dir / f"{file_id}.pdf"
            temp_paths.append(dest_path)

            file_bytes = 0
            with dest_path.open("wb") as out_fh:
                while True:
                    chunk = await upload.read(UPLOAD_CHUNK_BYTES)
                    if not chunk:
                        break
                    file_bytes += len(chunk)
                    batch_bytes += len(chunk)
                    if file_bytes > MAX_FILE_SIZE_BYTES:
                        raise HTTPException(
                            status_code=413,
                            detail=f"{safe_name}: File exceeds the 150 MB size limit.",
                        )
                    if running_session_bytes + batch_bytes > MAX_SESSION_TOTAL_BYTES:
                        raise HTTPException(
                            status_code=413,
                            detail="Total upload size exceeds the 500 MB session limit.",
                        )
                    out_fh.write(chunk)

            if file_bytes == 0:
                raise ValueError(f"{safe_name}: File is empty.")

            meta = inspect_pdf(dest_path)
            added_entries.append(
                {
                    "file_id": file_id,
                    "name": safe_name,
                    "path": dest_path,
                    "size_bytes": file_bytes,
                    "meta": meta,
                    "rotations": {},
                }
            )
    except HTTPException:
        for p in temp_paths:
            p.unlink(missing_ok=True)
        raise
    except ValueError as exc:
        for p in temp_paths:
            p.unlink(missing_ok=True)
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        for p in temp_paths:
            p.unlink(missing_ok=True)
        raise HTTPException(
            status_code=400, detail="An error occurred while uploading the PDF."
        ) from exc

    with STATE_LOCK:
        session = _get_session(session_id)
        if len(session["files"]) + len(added_entries) > MAX_FILES_PER_SESSION:
            for p in temp_paths:
                p.unlink(missing_ok=True)
            raise HTTPException(
                status_code=400,
                detail=f"Maximum {MAX_FILES_PER_SESSION} PDF files allowed per session.",
            )
        session["files"].extend(added_entries)
        session["total_bytes"] = int(session.get("total_bytes", 0)) + batch_bytes
        if session["reference"] is None and session["files"]:
            session["reference"] = {
                "file_id": session["files"][0]["file_id"],
                "page_index": 0,
            }
        return serialize_session(session)


@app.put("/api/sessions/{session_id}/reorder")
def reorder_files(session_id: str, req: ReorderRequest) -> dict:
    with STATE_LOCK:
        session = _get_session(session_id)
        current_map = {entry["file_id"]: entry for entry in session["files"]}
        if len(req.file_ids) != len(current_map) or set(req.file_ids) != set(current_map):
            raise HTTPException(status_code=400, detail="Invalid file order list.")

        session["files"] = [current_map[fid] for fid in req.file_ids]
        if req.sync_reference_to_first and session["files"]:
            session["reference"] = {
                "file_id": session["files"][0]["file_id"],
                "page_index": 0,
            }
        return serialize_session(session)


@app.put("/api/sessions/{session_id}/reference")
def set_reference(session_id: str, req: ReferenceRequest) -> dict:
    with STATE_LOCK:
        session = _get_session(session_id)
        entry = _find_file(session, req.file_id)
        meta: PdfMeta = entry["meta"]
        if req.page_index < 0 or req.page_index >= meta.page_count:
            raise HTTPException(status_code=400, detail="Invalid reference page number.")

        session["reference"] = {
            "file_id": req.file_id,
            "page_index": req.page_index,
        }
        return serialize_session(session)


@app.put("/api/sessions/{session_id}/files/{file_id}/pages/{page_index}/rotate")
def rotate_page(
    session_id: str,
    file_id: str,
    page_index: int,
    req: RotateRequest,
) -> dict:
    with STATE_LOCK:
        session = _get_session(session_id)
        entry = _find_file(session, file_id)
        meta: PdfMeta = entry["meta"]
        if page_index < 0 or page_index >= meta.page_count:
            raise HTTPException(status_code=400, detail="Invalid page number.")

        current = entry["rotations"].get(page_index, 0)
        if req.rotation is not None:
            new_rot = req.rotation % 360
        elif req.delta is not None:
            new_rot = (current + req.delta) % 360
        else:
            new_rot = (current + 90) % 360

        if new_rot == 0:
            entry["rotations"].pop(page_index, None)
        else:
            entry["rotations"][page_index] = new_rot

        return serialize_session(session)


def _delete_file_artifacts(session_dir: Path, file_entry: dict) -> None:
    file_path: Path = file_entry["path"]
    file_path.unlink(missing_ok=True)
    thumbs_dir = session_dir / "thumbs"
    if thumbs_dir.exists():
        prefix = f"{file_entry['file_id']}_"
        for thumb in thumbs_dir.iterdir():
            if thumb.name.startswith(prefix):
                thumb.unlink(missing_ok=True)


@app.delete("/api/sessions/{session_id}/files/{file_id}")
def delete_file(session_id: str, file_id: str) -> dict:
    with STATE_LOCK:
        session = _get_session(session_id)
        target_entry = _find_file(session, file_id)
        session["files"] = [e for e in session["files"] if e["file_id"] != file_id]
        session["total_bytes"] = max(
            0, int(session.get("total_bytes", 0)) - int(target_entry.get("size_bytes", 0))
        )
        _delete_file_artifacts(session["dir"], target_entry)

        ref = session.get("reference")
        if ref is not None and ref["file_id"] == file_id:
            if session["files"]:
                session["reference"] = {
                    "file_id": session["files"][0]["file_id"],
                    "page_index": 0,
                }
            else:
                session["reference"] = None

        return serialize_session(session)


@app.delete("/api/sessions/{session_id}/files")
def clear_files(session_id: str) -> dict:
    with STATE_LOCK:
        session = _get_session(session_id)
        for entry in session["files"]:
            _delete_file_artifacts(session["dir"], entry)
        session["files"] = []
        session["reference"] = None
        session["total_bytes"] = 0
        return serialize_session(session)


@app.get("/api/sessions/{session_id}/files/{file_id}/pages/{page_index}/thumb")
def get_page_thumbnail(
    session_id: str,
    file_id: str,
    page_index: int,
    rot: int | None = Query(default=None),
) -> Response:
    with STATE_LOCK:
        session = _get_session(session_id)
        entry = _find_file(session, file_id)
        meta: PdfMeta = entry["meta"]
        if page_index < 0 or page_index >= meta.page_count:
            raise HTTPException(status_code=404, detail="Page not found.")

        effective_rot = (rot if rot is not None else entry["rotations"].get(page_index, 0)) % 360
        pdf_path: Path = entry["path"]
        thumb_path: Path = session["dir"] / "thumbs" / f"{file_id}_p{page_index}_r{effective_rot}.jpg"

    if thumb_path.exists():
        return Response(
            content=thumb_path.read_bytes(),
            media_type="image/jpeg",
            headers={"Cache-Control": "public, max-age=3600"},
        )

    img_bytes = render_thumbnail_bytes(
        pdf_path, page_index, max_width=260, extra_rotation=effective_rot
    )
    thumb_path.write_bytes(img_bytes)
    return Response(
        content=img_bytes,
        media_type="image/jpeg",
        headers={"Cache-Control": "public, max-age=3600"},
    )


@app.get("/api/sessions/{session_id}/files/{file_id}/pages/{page_index}/preview")
def get_page_preview(
    session_id: str,
    file_id: str,
    page_index: int,
    which: Literal["before", "after"] = Query(default="after"),
    slide_preset: Literal["match_pdf", "16:9", "4:3", "a4_landscape", "a4_portrait"] = Query(
        default="match_pdf"
    ),
    mode: Literal["contain", "cover", "stretch"] = Query(default="contain"),
    bg_mode: Literal["auto", "white", "black", "custom"] = Query(default="auto"),
    bg_color: str = Query(default="#ffffff"),
    auto_trim: bool = Query(default=False),
    rot: int | None = Query(default=None),
) -> Response:
    with STATE_LOCK:
        session = _get_session(session_id)
        entry = _find_file(session, file_id)
        meta: PdfMeta = entry["meta"]
        if page_index < 0 or page_index >= meta.page_count:
            raise HTTPException(status_code=404, detail="Page not found.")

        effective_rot = (rot if rot is not None else entry["rotations"].get(page_index, 0)) % 360
        pdf_path: Path = entry["path"]
        target = get_effective_target(session)
        if target is None:
            p = meta.pages[page_index]
            target = (p.width_pt, p.height_pt)
        else:
            ref = session.get("reference")
            if (
                rot is not None
                and ref is not None
                and ref["file_id"] == file_id
                and int(ref["page_index"]) == page_index
            ):
                p = meta.pages[page_index]
                target = (
                    (p.height_pt, p.width_pt)
                    if effective_rot in (90, 270)
                    else (p.width_pt, p.height_pt)
                )

    slide_w_pt, slide_h_pt = resolve_slide_size_pt(slide_preset, target[0], target[1])
    options = SlideOptions(
        mode=mode,
        bg_mode=bg_mode,
        bg_color=bg_color,
        auto_trim=auto_trim,
    )
    img_bytes, detected_hex = render_preview_bytes(
        pdf_path,
        page_index,
        which=which,
        slide_w_pt=slide_w_pt,
        slide_h_pt=slide_h_pt,
        options=options,
        extra_rotation=effective_rot,
        max_side=900,
    )

    headers = {
        "Cache-Control": "no-store",
        "X-Target-Width-Mm": str(round(slide_w_pt * MM_PER_INCH / PT_PER_INCH, 1)),
        "X-Target-Height-Mm": str(round(slide_h_pt * MM_PER_INCH / PT_PER_INCH, 1)),
    }
    if detected_hex:
        headers["X-Detected-Bg"] = detected_hex

    return Response(content=img_bytes, media_type="image/jpeg", headers=headers)


def _evict_oldest_jobs_locked() -> None:
    while len(JOBS) >= MAX_JOBS:
        victim = next(
            (jid for jid, j in JOBS.items() if j["status"] in ("completed", "error")),
            next(iter(JOBS)),
        )
        JOBS.pop(victim, None)


def _run_convert_job(
    job_id: str,
    file_entries: list[dict],
    ref_w_pt: float,
    ref_h_pt: float,
    slide_preset: Literal["match_pdf", "16:9", "4:3", "a4_landscape", "a4_portrait"],
    options: SlideOptions,
    output_mode: Literal["merged", "separate"],
    output_dir: Path,
) -> None:
    def _on_progress(done_pages: int, total_pages: int, current_file: str) -> None:
        pct = min(99, int(round(done_pages * 100 / max(total_pages, 1))))
        with STATE_LOCK:
            job = JOBS.get(job_id)
            if job is not None:
                job["processed_pages"] = done_pages
                job["total_pages"] = total_pages
                job["percent"] = pct
                job["current_file"] = current_file

    try:
        with STATE_LOCK:
            if job_id in JOBS:
                JOBS[job_id]["status"] = "running"

        result = process_pptx_batch(
            file_entries=file_entries,
            ref_w_pt=ref_w_pt,
            ref_h_pt=ref_h_pt,
            slide_preset=slide_preset,
            options=options,
            output_mode=output_mode,
            output_dir=output_dir,
            progress_cb=_on_progress,
        )

        with STATE_LOCK:
            job = JOBS.get(job_id)
            if job is not None:
                job["status"] = "completed"
                job["processed_pages"] = result["stats"]["total_pages"]
                job["total_pages"] = result["stats"]["total_pages"]
                job["percent"] = 100
                job["output_path"] = result["output_path"]
                job["download_name"] = result["download_name"]
                job["media_type"] = result["media_type"]
                job["stats"] = result["stats"]
    except ValueError as exc:
        with STATE_LOCK:
            job = JOBS.get(job_id)
            if job is not None:
                job["status"] = "error"
                job["error"] = str(exc)
    except Exception:
        logger.exception("PowerPoint conversion failed for job %s", job_id)
        with STATE_LOCK:
            job = JOBS.get(job_id)
            if job is not None:
                job["status"] = "error"
                job["error"] = (
                    "An unexpected error occurred while creating the PowerPoint presentation."
                )


@app.post("/api/sessions/{session_id}/convert")
def start_convert(session_id: str, req: ConvertRequest) -> dict[str, str]:
    with STATE_LOCK:
        session = _get_session(session_id)
        if not session["files"]:
            raise HTTPException(status_code=400, detail="Please upload at least one PDF first.")

        target = get_effective_target(session)
        if target is None:
            raise HTTPException(status_code=400, detail="Could not determine a reference page.")

        file_entries = [
            {
                "path": entry["path"],
                "name": entry["name"],
                "page_count": entry["meta"].page_count,
                "rotations": dict(entry["rotations"]),
            }
            for entry in session["files"]
        ]
        total_pages = sum(item["page_count"] for item in file_entries)
        job_id = uuid.uuid4().hex
        output_dir = session["dir"] / "outputs" / job_id

        _evict_oldest_jobs_locked()
        JOBS[job_id] = {
            "job_id": job_id,
            "session_id": session_id,
            "status": "queued",
            "processed_pages": 0,
            "total_pages": total_pages,
            "percent": 0,
            "current_file": file_entries[0]["name"],
            "download_name": None,
            "media_type": None,
            "output_path": None,
            "stats": None,
            "error": None,
        }

    options = SlideOptions(
        mode=req.mode,
        bg_mode=req.bg_mode,
        bg_color=req.bg_color,
        dpi=req.dpi,
        image_format=req.image_format,
        jpeg_quality=req.jpeg_quality,
        lock_images=req.lock_images,
        auto_trim=req.auto_trim,
    )

    worker = threading.Thread(
        target=_run_convert_job,
        args=(
            job_id,
            file_entries,
            target[0],
            target[1],
            req.slide_preset,
            options,
            req.output_mode,
            output_dir,
        ),
        daemon=True,
    )
    worker.start()

    return {"job_id": job_id}


@app.get("/api/jobs/{job_id}")
def get_job_status(job_id: str) -> dict:
    _validate_hex_id(job_id, "job ID")
    with STATE_LOCK:
        job = JOBS.get(job_id)
        if job is None:
            raise HTTPException(status_code=404, detail="Job not found.")
        return {
            "job_id": job["job_id"],
            "status": job["status"],
            "processed_pages": job["processed_pages"],
            "total_pages": job["total_pages"],
            "percent": job["percent"],
            "current_file": job["current_file"],
            "download_name": job["download_name"],
            "media_type": job["media_type"],
            "stats": job["stats"],
            "error": job["error"],
        }


def get_completed_job_file(job_id: str) -> tuple[Path, str]:
    """Return (output_path, download_name) for a completed job."""
    if not HEX_ID_RE.fullmatch(job_id):
        raise ValueError("Invalid job ID format.")
    with STATE_LOCK:
        job = JOBS.get(job_id)
        if job is None:
            raise ValueError("Job not found.")
        if job["status"] != "completed" or job["output_path"] is None:
            raise ValueError("Output file is not ready yet.")
        output_path = Path(job["output_path"])
        download_name = str(job["download_name"] or "presentation.pptx")

    if not output_path.exists():
        raise ValueError("Output file not found.")
    return output_path, download_name


@app.get("/api/jobs/{job_id}/download")
def download_job_output(job_id: str) -> FileResponse:
    _validate_hex_id(job_id, "job ID")
    with STATE_LOCK:
        job = JOBS.get(job_id)
        if job is None:
            raise HTTPException(status_code=404, detail="Job not found.")
        if job["status"] != "completed" or job["output_path"] is None:
            raise HTTPException(status_code=400, detail="Output file is not ready yet.")
        output_path: Path = job["output_path"]
        download_name: str = job["download_name"]
        media_type: str = job["media_type"]

    if not output_path.exists():
        raise HTTPException(status_code=404, detail="Output file not found.")

    return FileResponse(
        path=output_path,
        media_type=media_type,
        headers={"Content-Disposition": build_content_disposition(download_name)},
    )
