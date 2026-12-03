# PDF to PowerPoint Visual Converter

A standalone, offline-ready studio that converts PDF pages into crisp **visual PowerPoint (`.pptx`) slides** — ensuring text fonts never shift, tables never break, and backgrounds remain completely intact. Available as an **in-browser web app**, a **standalone Windows desktop executable (`.exe`)**, or a **local Python app**.

## Quick Access

- **Live Web App (No Install Required):** [https://beratbesli.github.io/pdf-to-pptx-visual/](https://beratbesli.github.io/pdf-to-pptx-visual/)
  - Runs 100% locally inside your browser — PDFs never leave your device.
- **Windows Desktop App (`.exe`):** [Download Latest Release (`PDF-to-PPTX-Visual.exe`)](https://github.com/beratbesli/pdf-to-pptx-visual/releases/latest)
  - Opens a native desktop window (no Python installation needed).
  - *SmartScreen note:* Because this open-source executable is unsigned, Windows Defender SmartScreen may show a warning on first launch — click **More info → Run anyway**, or build the `.exe` directly from source below.

## Why Visual Slide Conversion?

Traditional PDF-to-PowerPoint converters attempt to reconstruct editable text boxes and vector graphics, which frequently breaks custom typography, mathematical formulas, layered graphics, or dark/textured slide backgrounds. **PDF to PowerPoint Visual Converter** treats every PDF page like a photograph, flattening it at high resolution onto full-bleed PowerPoint slides.

## Key Features

- **Slide Size Presets**:
  - **Match PDF**: Automatically matches the reference PDF page dimensions (safely clamped within PowerPoint's supported `[72 pt, 4000 pt]` limits).
  - **16:9 Wide** (`960 × 540 pt` / `338.7 × 190.5 mm`)
  - **4:3 Classic** (`720 × 540 pt` / `254.0 × 190.5 mm`)
  - **A4 Landscape** (`841.89 × 595.28 pt`) & **A4 Portrait** (`595.28 × 841.89 pt`)
- **Zero Text or Background Corruption**: Renders crisp full-bleed slides using 4:4:4 JPEG (`subsampling=0`, 92% quality) or lossless PNG at 150 / 200 / 300 DPI (with automatic minimum 1440 px long-edge boost when DPI >= 150).
- **Slide Image Locking (`a:picLocks`)**: Locks slide image position, size, and rotation so you can draw or add speaker/annotation boxes in PowerPoint without accidentally dragging the slide background.
- **Smart Edge Color Fill (`Auto Edge`)**: Samples edge pixels to match your document's background color seamlessly when fitting pages onto different aspect ratios (or choose White, Black, or a Custom color).
- **Interactive Before/After Modal**: Compare original PDF pages side-by-side against live slide presets (`Match PDF`, `16:9`, `4:3`, `A4`), layout modes (`Fit`, `Fill & Crop`, `Stretch`), margin trimming, and 90° rotation.
- **Batch Multi-PDF Support**: Combine multiple PDFs into a single `.pptx` presentation or export separate `.pptx` decks inside a `.zip` archive.

## Setup & Usage

### Prerequisites
- Python 3.11+

### Installation
```bash
python -m venv .venv
```

**Windows:**
```powershell
.venv\Scripts\pip.exe install -r requirements.txt
```

**macOS / Linux:**
```bash
.venv/bin/pip install -r requirements.txt
```

### Running the Application
- **Windows:** Double-click `start.bat`, or run:
  ```powershell
  .venv\Scripts\python.exe app.py
  ```
- **macOS / Linux:**
  ```bash
  .venv/bin/python app.py
  ```

By default, `app.py` binds locally to `http://127.0.0.1:8766` (automatically picking the next open port if busy) and launches a **native desktop window** via `pywebview`. Pass `--browser` to open in your default web browser instead.

### Building the Windows Executable

```powershell
.venv\Scripts\python.exe build_exe.py
```

Outputs `dist\PDF-to-PPTX-Visual.exe`.

## API Overview

| Method | Endpoint | Description |
| --- | --- | --- |
| `POST` | `/api/sessions` | Create an isolated conversion session |
| `POST` | `/api/sessions/{session_id}/files` | Upload one or more PDF files |
| `PUT` | `/api/sessions/{session_id}/reorder` | Reorder uploaded PDFs |
| `PUT` | `/api/sessions/{session_id}/reference` | Set reference page for `Match PDF` sizing |
| `PUT` | `/api/sessions/{session_id}/files/{file_id}/pages/{page_index}/rotate` | Rotate a page clockwise |
| `GET` | `/api/sessions/{session_id}/files/{file_id}/pages/{page_index}/preview` | Render Before/After slide JPEG preview |
| `POST` | `/api/sessions/{session_id}/convert` | Start background `.pptx` conversion job |
| `GET` | `/api/jobs/{job_id}` | Poll conversion progress and stats |
| `GET` | `/api/jobs/{job_id}/download` | Download final `.pptx` or `.zip` output |

## Security & Privacy

- **100% Local Processing**: All PDF rendering and PowerPoint assembly run strictly on `127.0.0.1` — your files are never uploaded to external servers.
- **DNS Rebinding & CSRF Protection**: Enforces strict `Host` allowlisting (`127.0.0.1`, `localhost`, `[::1]`) and `Origin` checks on all state-mutating requests.
- **Security Headers**: Adds `X-Content-Type-Options: nosniff`, `X-Frame-Options: DENY`, `Referrer-Policy: no-referrer`, and strict `Content-Security-Policy` to every response.
- **Safe File Handling & Bounds**: Filenames are sanitized against path traversal and reserved OS names, output artifacts use isolated UUID filenames, uploads stream with file/session size limits (150 MB/file, 500 MB/session, 500 pages/PDF max), and temporary directories are cleaned up automatically.

## Testing

```powershell
.venv\Scripts\pytest.exe -v
```
