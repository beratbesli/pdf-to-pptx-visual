# PDF to PowerPoint Visual Converter

Convert PDF pages into crisp **visual PowerPoint (`.pptx`) slides** — ensuring fonts never shift and backgrounds remain completely intact.

## Use It Now

- **Web App (No Install):** [https://beratbesli.github.io/pdf-to-pptx-visual/](https://beratbesli.github.io/pdf-to-pptx-visual/) — runs 100% locally in your browser.
- **Windows App (`.exe`):** [Download Latest Release](https://github.com/beratbesli/pdf-to-pptx-visual/releases/latest) — standalone desktop window (no Python needed). *If Windows SmartScreen warns on first launch, click **More info → Run anyway**.*

## Features

- **Slide Presets:** Match PDF, 16:9 Wide, 4:3 Classic, A4 Landscape, and A4 Portrait.
- **Layout Modes:** Fit (Contain), Fill & Crop (Cover), and Stretch.
- **Slide Image Locking:** Locks slide image position, size, and rotation (`a:picLocks`) so annotations won't shift backgrounds.
- **Visual Controls:** Auto Edge color fill, auto-trim margins, 90° clockwise rotation, and live Before/After slide preview.
- **Flexible Output:** Export 150–300 DPI JPEG/PNG slides as a single `.pptx` deck or separate decks in a `.zip` archive.

## Run from Source

Requires **Python 3.11+**. On Windows, you can also double-click `start.bat`.

```powershell
python -m venv .venv
.venv\Scripts\pip.exe install -r requirements.txt
.venv\Scripts\python.exe app.py        # Native desktop window (--browser opens browser)
```

Build `.exe` / run tests:

```powershell
.venv\Scripts\python.exe build_exe.py  # Outputs dist\PDF-to-PPTX-Visual.exe
.venv\Scripts\pytest.exe -v
```

## Privacy

100% local processing — your files never leave your browser or machine (`127.0.0.1`).
