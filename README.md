# Media Converter

Offline Windows GUI that converts PDF, PowerPoint, HEIC and image files to JPEG or PNG.

## Features

| Source | Output | Engine |
| --- | --- | --- |
| PDF (`.pdf`) | One image per page | [pypdfium2](https://github.com/pypdfium2-team/pypdfium2) (PDFium) |
| PowerPoint (`.pptx`, `.ppt`, `.ppsx`, `.pps`, `.pptm`, `.odp`) | One image per slide | Installed Microsoft PowerPoint (COM) |
| HEIC / HEIF (iPhone photos) | One image | [pillow-heif](https://github.com/bigcat88/pillow_heif) |
| PNG, JPG, WEBP, BMP, TIFF, GIF | One image (TIFF: one per page) | [Pillow](https://python-pillow.org/) |

- Output format: JPEG (quality 75-100) or PNG.
- Resolution for PDF pages and slides: 96, 150, 200 or 300 DPI.
- Drag and drop files or folders into the list.
- Save next to the source file, or in one folder.
- Optional: put the pages of a multi-page file (PDF, slides, TIFF) in a folder with the file name.
- Photos keep their EXIF data and correct rotation.
- No internet connection is necessary.

## Requirements

- Windows 10 or 11.
- Microsoft PowerPoint, only for PowerPoint files.

The application opens PowerPoint files in the installed PowerPoint, read-only and with macros disabled.
It closes PowerPoint after the conversion only when it started PowerPoint itself.

## Quick start

1. Run `dist\MediaConverter.exe`.
2. Drop files into the list, or click **Add files…**.
3. Select the output format and resolution.
4. Click **Convert**.
5. Click **Open folder** to see the result.

The application stores its settings in `%APPDATA%\MediaConverter\settings.json`.

## Development

```powershell
pip install -r requirements.txt
python media_converter.py      # run from source
python build.py                # build dist\MediaConverter.exe (single file)
```

| File | Purpose |
| --- | --- |
| `media_converter.py` | The application |
| `build.py` | PyInstaller build: makes the icon, builds a one-file windowed exe |
| `requirements.txt` | Python dependencies |

### Add a new source format

1. Write a generator `pages_<name>(src, opts)` that yields `(index, count, PIL.Image)`.
2. Add the extensions to a new `*_EXT` set and to `SUPPORTED_EXT`.
3. Return the generator from `page_source()`.

## Releasing

Push a version tag (`v*`). GitHub Actions (`.github/workflows/release.yml`) builds the exe
and attaches it to a GitHub Release.
