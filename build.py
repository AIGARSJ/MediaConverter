"""Build a standalone MediaConverter.exe with PyInstaller.

Usage:  python build.py
Output: dist\\MediaConverter.exe
"""

import shutil
import subprocess
import sys
from pathlib import Path

from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parent
STAGE = ROOT / "build" / "stage"


def make_icon(path):
    """Blue tile with two stacked pages and an arrow (convert)."""
    size = 256
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((8, 8, 248, 248), radius=52, fill=(37, 99, 235))
    d.rounded_rectangle((52, 44, 148, 160), radius=12, fill=(191, 219, 254))
    d.rounded_rectangle((108, 96, 204, 212), radius=12, fill="white")
    d.polygon([(64, 176), (64, 216), (100, 196)], fill="white")
    img.save(path, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])


def main():
    shutil.rmtree(ROOT / "build", ignore_errors=True)
    STAGE.mkdir(parents=True)
    icon = STAGE / "icon.ico"
    make_icon(icon)

    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean", "--onefile", "--windowed", "--noupx",
        "--name", "MediaConverter",
        "--icon", str(icon),
        "--add-data", f"{icon};.",
        "--collect-data", "customtkinter",
        "--collect-all", "tkinterdnd2",
        "--collect-all", "pypdfium2",
        "--collect-all", "pypdfium2_raw",
        "--collect-all", "pillow_heif",
        "--hidden-import", "win32com.client",
        str(ROOT / "media_converter.py"),
    ]
    subprocess.run(cmd, check=True, cwd=ROOT)
    exe = ROOT / "dist" / "MediaConverter.exe"
    print(f"\nBuilt {exe} ({exe.stat().st_size / 2**20:.0f} MB)")


if __name__ == "__main__":
    main()
