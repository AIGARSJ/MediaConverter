"""Unit tests for the conversion logic (no GUI). Run: python -m unittest discover -s tests"""

import sys
import tempfile
import threading
import unittest
from pathlib import Path

from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from media_converter import Cancelled, Options, convert_file, output_path, page_folder  # noqa: E402


def make_pdf(path, pages):
    first, *rest = [Image.new("RGB", (200, 300), "white") for _ in range(pages)]
    first.save(path, save_all=True, append_images=rest)


class OutputPathTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def test_single_page_keeps_stem(self):
        self.assertEqual(output_path(self.dir / "a.png", self.dir, 0, 1, ".jpg").name, "a.jpg")

    def test_multi_page_is_zero_padded(self):
        self.assertEqual(output_path(self.dir / "d.pdf", self.dir, 4, 12, ".jpg").name, "d_05.jpg")
        self.assertEqual(output_path(self.dir / "d.pdf", self.dir, 0, 150, ".jpg").name, "d_001.jpg")

    def test_never_overwrites_source(self):
        src = self.dir / "photo.jpg"
        src.write_bytes(b"x")
        self.assertEqual(output_path(src, self.dir, 0, 1, ".jpg").name, "photo (1).jpg")

    def test_page_folder_reuses_empty_and_skips_used(self):
        src = self.dir / "doc.pdf"
        (self.dir / "doc").mkdir()
        self.assertEqual(page_folder(src, self.dir).name, "doc")
        (self.dir / "doc" / "old.jpg").write_bytes(b"x")
        self.assertEqual(page_folder(src, self.dir).name, "doc (1)")


class ConvertFileTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def convert(self, name, **opts):
        return convert_file(self.dir / name, self.dir, Options(dpi=72, **opts), threading.Event())

    def test_transparent_png_to_jpeg(self):
        Image.new("RGBA", (40, 20), (255, 0, 0, 0)).save(self.dir / "t.png")
        (out,) = self.convert("t.png")
        with Image.open(out) as img:
            self.assertEqual((img.format, img.mode), ("JPEG", "RGB"))
            self.assertEqual(img.getpixel((0, 0)), (255, 255, 255))  # transparency -> white

    def test_cmyk_jpeg_to_png(self):
        Image.new("CMYK", (20, 20), (0, 255, 0, 0)).save(self.dir / "c.jpg")
        (out,) = self.convert("c.jpg", fmt="PNG")
        with Image.open(out) as img:
            self.assertEqual(img.mode, "RGB")

    def test_icc_profile_is_kept(self):
        from PIL import ImageCms
        icc = ImageCms.ImageCmsProfile(ImageCms.createProfile("sRGB")).tobytes()
        Image.new("RGB", (20, 20)).save(self.dir / "p.png", icc_profile=icc)
        for fmt in ("JPEG", "PNG"):
            out = self.convert("p.png", fmt=fmt)[0]
            with Image.open(out) as img:
                self.assertEqual(img.info.get("icc_profile"), icc, fmt)

    def test_pdf_pages_without_subfolder(self):
        make_pdf(self.dir / "d.pdf", 3)
        names = [p.relative_to(self.dir).as_posix() for p in self.convert("d.pdf", fmt="PNG")]
        self.assertEqual(names, ["d_01.png", "d_02.png", "d_03.png"])

    def test_pdf_pages_with_subfolder_twice(self):
        make_pdf(self.dir / "d.pdf", 2)
        first = [p.relative_to(self.dir).as_posix() for p in self.convert("d.pdf", subfolder=True)]
        second = [p.relative_to(self.dir).as_posix() for p in self.convert("d.pdf", subfolder=True)]
        self.assertEqual(first, ["d/d_01.jpg", "d/d_02.jpg"])
        self.assertEqual(second, ["d (1)/d_01.jpg", "d (1)/d_02.jpg"])

    def test_single_page_ignores_subfolder(self):
        Image.new("RGB", (10, 10)).save(self.dir / "s.bmp")
        (out,) = self.convert("s.bmp", subfolder=True)
        self.assertEqual(out.parent, self.dir)

    def test_cancel_stops_before_writing(self):
        make_pdf(self.dir / "d.pdf", 2)
        cancel = threading.Event()
        cancel.set()
        with self.assertRaises(Cancelled):
            convert_file(self.dir / "d.pdf", self.dir, Options(dpi=72), cancel)
        self.assertEqual(list(self.dir.glob("*.jpg")), [])


if __name__ == "__main__":
    unittest.main()
