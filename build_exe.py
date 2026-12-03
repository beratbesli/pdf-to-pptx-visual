from __future__ import annotations

from pathlib import Path
import subprocess
import sys

from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parent
ASSETS_DIR = ROOT / "assets"
ICON_PATH = ASSETS_DIR / "app.ico"
APP_NAME = "PDF-to-PPTX-Visual"


def generate_icon(path: Path) -> None:
    """Create a multi-resolution Windows .ico representing PowerPoint slide conversion."""
    path.parent.mkdir(parents=True, exist_ok=True)
    size = 256
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    # Dark rounded studio tile background with orange border
    draw.rounded_rectangle(
        (12, 12, 244, 244),
        radius=52,
        fill=(24, 18, 16, 255),
        outline=(249, 115, 22, 255),
        width=8,
    )
    # Presentation slide screen
    draw.rounded_rectangle(
        (38, 56, 218, 184),
        radius=18,
        fill=(234, 88, 12, 255),
        outline=(254, 215, 170, 255),
        width=7,
    )
    # Minimal bold "P" glyph on slide
    draw.line((96, 86, 96, 154), fill=(255, 255, 255, 255), width=14)
    draw.arc((90, 82, 162, 130), start=-90, end=90, fill=(255, 255, 255, 255), width=14)
    draw.line((96, 89, 130, 89), fill=(255, 255, 255, 255), width=14)
    draw.line((96, 123, 130, 123), fill=(255, 255, 255, 255), width=14)
    # Stand base
    draw.line((128, 184, 128, 210), fill=(254, 215, 170, 255), width=10)
    draw.line((88, 210, 168, 210), fill=(254, 215, 170, 255), width=10)

    img.save(
        path,
        format="ICO",
        sizes=[(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)],
    )


def main() -> None:
    generate_icon(ICON_PATH)
    add_data_sep = ";" if sys.platform == "win32" else ":"

    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onefile",
        "--windowed",
        "--name",
        APP_NAME,
        "--icon",
        str(ICON_PATH),
        "--add-data",
        f"{ROOT / 'static'}{add_data_sep}static",
        "--collect-all",
        "webview",
        "--hidden-import",
        "uvicorn.logging",
        "--hidden-import",
        "uvicorn.loops.auto",
        "--hidden-import",
        "uvicorn.protocols.http.auto",
        "--hidden-import",
        "uvicorn.lifespan.on",
        "--exclude-module",
        "onnxruntime",
        "--exclude-module",
        "numpy",
        "--exclude-module",
        "pymupdf_layout",
        "--exclude-module",
        "pymupdf4llm",
        "--exclude-module",
        "pytest",
        "--exclude-module",
        "httpx",
        "--exclude-module",
        "tkinter",
        "--exclude-module",
        "matplotlib",
        "--exclude-module",
        "scipy",
        str(ROOT / "app.py"),
    ]
    print("Building", APP_NAME, "...")
    subprocess.run(cmd, cwd=str(ROOT), check=True)
    exe_path = ROOT / "dist" / f"{APP_NAME}.exe"
    if exe_path.exists():
        mb = exe_path.stat().st_size / (1024 * 1024)
        print(f"Build complete: {exe_path} ({mb:.1f} MB)")


if __name__ == "__main__":
    main()
