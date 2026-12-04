"""Comprehensive end-to-end test suite for Office Compressor (runs in temp dir only)."""

from __future__ import annotations

import gc
import io
import os
import random
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

import docx
import fitz
import openpyxl
import pptx
import pptx.util
from PIL import Image, ImageDraw

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from compressor import (  # noqa: E402
    CompressionOptions,
    compress_batch,
    compress_file,
    detect_office_suite,
    discover_files,
)
from compressor.legacy_office_comp import COM_LOCK  # noqa: E402


def _make_noisy_photo(width: int, height: int, seed: int = 42) -> Image.Image:
    """Create a realistic high-entropy gradient+noise RGB image that compresses meaningfully."""
    rng = random.Random(seed)
    img = Image.new("RGB", (width, height))
    draw = ImageDraw.Draw(img)
    for y in range(0, height, 8):
        r = (y * 255 // max(1, height)) % 256
        g = (120 + y * 90 // max(1, height)) % 256
        b = (255 - y * 200 // max(1, height)) % 256
        draw.rectangle((0, y, width, y + 8), fill=(r, g, b))
    for _ in range(1500):
        x0 = rng.randint(0, width - 20)
        y0 = rng.randint(0, height - 20)
        col = (rng.randint(0, 255), rng.randint(0, 255), rng.randint(0, 255))
        draw.ellipse((x0, y0, x0 + 25, y0 + 25), fill=col)
    return img


def _make_rgba_badge(width: int, height: int) -> Image.Image:
    """Create an RGBA PNG with real transparency (alpha < 255) and fine detail."""
    img = Image.new("RGBA", (width, height), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    for step in range(0, min(width, height) // 2, 12):
        alpha = max(40, 255 - step // 2)
        draw.ellipse(
            (step, step, width - step, height - step),
            outline=(37, 99, 235, alpha),
            width=8,
        )
    draw.rectangle((width // 4, height // 4, 3 * width // 4, 3 * height // 4), fill=(250, 204, 21, 180))
    return img


class OfficeCompressorTests(unittest.TestCase):
    def setUp(self) -> None:
        self._td = tempfile.TemporaryDirectory(prefix="oc_test_")
        self.tmp = Path(self._td.name)

    def tearDown(self) -> None:
        self._td.cleanup()

    def test_01_images_and_alpha_preservation(self) -> None:
        photo = _make_noisy_photo(2600, 1800)
        rgba = _make_rgba_badge(1200, 1200)

        jpg_src = self.tmp / "photo.jpg"
        photo.save(jpg_src, format="JPEG", quality=98)

        png_opaque_src = self.tmp / "opaque.png"
        photo.resize((1600, 1100)).save(png_opaque_src, format="PNG")

        png_alpha_src = self.tmp / "alpha.png"
        rgba.save(png_alpha_src, format="PNG")

        webp_src = self.tmp / "pic.webp"
        photo.resize((1800, 1200)).save(webp_src, format="WEBP", quality=95)

        tiff_src = self.tmp / "scan.tiff"
        photo.resize((1400, 1000)).save(tiff_src, format="TIFF")

        out_dir = self.tmp / "out_imgs"
        opts = CompressionOptions(level="balanced", output_dir=out_dir)

        for src in (jpg_src, png_opaque_src, png_alpha_src, webp_src, tiff_src):
            res = compress_file(src, opts)
            self.assertEqual(res.status, "done", f"{src.name} failed: {res.message}")
            self.assertIsNotNone(res.dst)
            assert res.dst is not None
            self.assertLess(res.new_size, res.orig_size, f"{src.name} did not shrink")
            with Image.open(res.dst) as check:
                check.load()
                if src == png_alpha_src:
                    rgba_out = check.convert("RGBA")
                    lo, _ = rgba_out.getchannel("A").getextrema()
                    self.assertLess(lo, 255, "Alpha transparency was lost!")

    def test_02_pdf_compression_preserves_text(self) -> None:
        pdf_src = self.tmp / "report.pdf"
        photo = _make_noisy_photo(2400, 1600)
        rgba = _make_rgba_badge(1000, 1000)

        jpg_buf = io.BytesIO()
        photo.save(jpg_buf, format="JPEG", quality=98)
        png_buf = io.BytesIO()
        rgba.save(png_buf, format="PNG")

        doc = fitz.open()
        p1 = doc.new_page(width=595, height=842)
        p1.insert_text((50, 70), "CONFIDENTIAL QUARTERLY REPORT 2026", fontsize=16)
        p1.insert_image(fitz.Rect(50, 100, 545, 450), stream=jpg_buf.getvalue())

        p2 = doc.new_page(width=595, height=842)
        p2.insert_text((50, 70), "PAGE TWO TRANSPARENT DIAGRAM", fontsize=16)
        p2.insert_image(fitz.Rect(80, 120, 480, 520), stream=png_buf.getvalue())
        doc.save(pdf_src)
        doc.close()

        opts = CompressionOptions(level="strong", output_dir=self.tmp / "out_pdf")
        res = compress_file(pdf_src, opts)
        self.assertEqual(res.status, "done", res.message)
        assert res.dst is not None
        self.assertLess(res.new_size, res.orig_size * 0.7)

        out_doc = fitz.open(res.dst)
        self.assertEqual(len(out_doc), 2)
        self.assertIn("CONFIDENTIAL QUARTERLY REPORT 2026", out_doc[0].get_text())
        self.assertIn("PAGE TWO TRANSPARENT DIAGRAM", out_doc[1].get_text())
        out_doc.close()

    def test_03_modern_office_docx_xlsx_pptx(self) -> None:
        photo = _make_noisy_photo(2200, 1500)
        rgba = _make_rgba_badge(1000, 1000)
        jpg_path = self.tmp / "img1.jpg"
        png_opaque_path = self.tmp / "img2.png"
        png_alpha_path = self.tmp / "img3.png"
        photo.save(jpg_path, format="JPEG", quality=98)
        photo.resize((1400, 950)).save(png_opaque_path, format="PNG")
        rgba.save(png_alpha_path, format="PNG")

        # DOCX
        docx_src = self.tmp / "sample.docx"
        d = docx.Document()
        d.add_paragraph("Word 压缩测试文档")
        d.add_picture(str(jpg_path), width=docx.shared.Inches(5))
        d.add_picture(str(png_opaque_path), width=docx.shared.Inches(4))
        d.add_picture(str(png_alpha_path), width=docx.shared.Inches(3))
        d.save(docx_src)

        # XLSX
        xlsx_src = self.tmp / "sample.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws["A1"] = "Excel 压缩测试"
        ws.add_image(openpyxl.drawing.image.Image(str(jpg_path)), "B2")
        ws.add_image(openpyxl.drawing.image.Image(str(png_opaque_path)), "B20")
        wb.save(xlsx_src)

        # PPTX
        pptx_src = self.tmp / "sample.pptx"
        prs = pptx.Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide.shapes.add_picture(str(jpg_path), pptx.util.Inches(0.5), pptx.util.Inches(0.5), width=pptx.util.Inches(5))
        slide.shapes.add_picture(str(png_opaque_path), pptx.util.Inches(5.6), pptx.util.Inches(0.5), width=pptx.util.Inches(4))
        slide.shapes.add_picture(str(png_alpha_path), pptx.util.Inches(2.0), pptx.util.Inches(3.5), width=pptx.util.Inches(3))
        prs.save(pptx_src)

        opts = CompressionOptions(level="balanced", output_dir=self.tmp / "out_ooxml")
        for src in (docx_src, xlsx_src, pptx_src):
            res = compress_file(src, opts)
            self.assertEqual(res.status, "done", f"{src.name}: {res.message}")
            assert res.dst is not None
            self.assertLess(res.new_size, res.orig_size * 0.65, f"{src.name} insufficient compression")

        # Verify compressed files reopen cleanly
        d_out = docx.Document(self.tmp / "out_ooxml" / "sample.docx")
        self.assertEqual(d_out.paragraphs[0].text, "Word 压缩测试文档")
        wb_out = openpyxl.load_workbook(self.tmp / "out_ooxml" / "sample.xlsx")
        self.assertEqual(wb_out.active["A1"].value, "Excel 压缩测试")
        wb_out.close()
        prs_out = pptx.Presentation(self.tmp / "out_ooxml" / "sample.pptx")
        self.assertEqual(len(prs_out.slides), 1)

    def test_04_legacy_office_com_doc_xls_ppt(self) -> None:
        suite = detect_office_suite()
        if not any(suite.values()):
            self.skipTest("No local Office/WPS detected")

        import pythoncom
        import win32com.client

        photo = _make_noisy_photo(1800, 1200)
        jpg_path = self.tmp / "legacy_pic.jpg"
        photo.save(jpg_path, format="JPEG", quality=98)

        # Build modern OOXML first, then convert to .doc / .xls / .ppt via COM
        src_docx = self.tmp / "temp_src.docx"
        d = docx.Document()
        d.add_paragraph("Legacy DOC Test")
        d.add_picture(str(jpg_path), width=docx.shared.Inches(5))
        d.save(src_docx)

        src_xlsx = self.tmp / "temp_src.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws["A1"] = "Legacy XLS Test"
        ws.add_image(openpyxl.drawing.image.Image(str(jpg_path)), "B2")
        wb.save(src_xlsx)

        src_pptx = self.tmp / "temp_src.pptx"
        prs = pptx.Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide.shapes.add_picture(str(jpg_path), pptx.util.Inches(0.5), pptx.util.Inches(0.5), width=pptx.util.Inches(6))
        prs.save(src_pptx)

        doc_legacy = self.tmp / "old.doc"
        xls_legacy = self.tmp / "old.xls"
        ppt_legacy = self.tmp / "old.ppt"

        with COM_LOCK:
            pythoncom.CoInitialize()
            try:
                if suite.get("word"):
                    wapp = win32com.client.DispatchEx("Word.Application")
                    try:
                        wapp.Visible = False
                        wapp.DisplayAlerts = 0
                        wdoc = wapp.Documents.Open(str(src_docx.resolve()), ReadOnly=True)
                        wdoc.SaveAs2(str(doc_legacy.resolve()), FileFormat=0)
                        wdoc.Close(False)
                    finally:
                        wapp.Quit()
                        wapp = None
                if suite.get("excel"):
                    eapp = win32com.client.DispatchEx("Excel.Application")
                    try:
                        eapp.Visible = False
                        eapp.DisplayAlerts = False
                        ewb = eapp.Workbooks.Open(str(src_xlsx.resolve()), UpdateLinks=0, ReadOnly=True)
                        ewb.SaveAs(str(xls_legacy.resolve()), FileFormat=56)
                        ewb.Close(False)
                    finally:
                        eapp.Quit()
                        eapp = None
                if suite.get("ppt"):
                    papp = win32com.client.DispatchEx("PowerPoint.Application")
                    try:
                        ppres = papp.Presentations.Open(str(src_pptx.resolve()), ReadOnly=True, Untitled=False, WithWindow=False)
                        ppres.SaveAs(str(ppt_legacy.resolve()), FileFormat=1)
                        ppres.Close()
                    finally:
                        papp.Quit()
                        papp = None
            finally:
                gc.collect()
                pythoncom.CoUninitialize()

        opts = CompressionOptions(
            level="balanced",
            output_dir=self.tmp / "out_legacy",
            keep_legacy_ext=False,
        )
        for src_path, expected_ext, checker in (
            (doc_legacy, ".docx", lambda p: docx.Document(p)),
            (xls_legacy, ".xlsx", lambda p: openpyxl.load_workbook(p).close()),
            (ppt_legacy, ".pptx", lambda p: pptx.Presentation(p)),
        ):
            if not src_path.exists():
                continue
            res = compress_file(src_path, opts)
            self.assertEqual(res.status, "done", f"{src_path.name}: {res.message}")
            assert res.dst is not None
            self.assertEqual(res.dst.suffix.lower(), expected_ext)
            self.assertLess(res.new_size, res.orig_size)
            checker(res.dst)

    def test_05_target_size_compression(self) -> None:
        photo = _make_noisy_photo(2600, 1800)
        jpg_src = self.tmp / "target_img.jpg"
        photo.save(jpg_src, format="JPEG", quality=98)

        # Target 150 KB image
        res_img = compress_file(
            jpg_src,
            CompressionOptions(target_bytes=150 * 1024, output_dir=self.tmp / "out_target"),
        )
        self.assertEqual(res_img.status, "done", res_img.message)
        self.assertLessEqual(res_img.new_size, 150 * 1024)

        # Target 250 KB PDF
        pdf_src = self.tmp / "target_doc.pdf"
        jpg_buf = io.BytesIO()
        photo.save(jpg_buf, format="JPEG", quality=98)
        doc = fitz.open()
        for i in range(2):
            page = doc.new_page(width=595, height=842)
            page.insert_text((40, 50), f"Target Test Page {i+1}")
            page.insert_image(fitz.Rect(40, 80, 550, 480), stream=jpg_buf.getvalue())
        doc.save(pdf_src)
        doc.close()

        res_pdf = compress_file(
            pdf_src,
            CompressionOptions(target_bytes=250 * 1024, output_dir=self.tmp / "out_target"),
        )
        self.assertEqual(res_pdf.status, "done", res_pdf.message)
        self.assertLessEqual(res_pdf.new_size, 250 * 1024)

        # Target 300 KB PPTX
        pptx_src = self.tmp / "target_slides.pptx"
        prs = pptx.Presentation()
        for _ in range(2):
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            slide.shapes.add_picture(str(jpg_src), pptx.util.Inches(0.5), pptx.util.Inches(0.5), width=pptx.util.Inches(6))
        prs.save(pptx_src)

        res_pptx = compress_file(
            pptx_src,
            CompressionOptions(target_bytes=300 * 1024, output_dir=self.tmp / "out_target"),
        )
        self.assertEqual(res_pptx.status, "done", res_pptx.message)
        self.assertLessEqual(res_pptx.new_size, 300 * 1024)
        pptx.Presentation(res_pptx.dst)

    def test_06_batch_folder_hierarchy_and_overwrite_and_never_bloat(self) -> None:
        root_in = self.tmp / "batch_in"
        sub_a = root_in / "dept_a" / "nested"
        sub_b = root_in / "dept_b"
        sub_a.mkdir(parents=True)
        sub_b.mkdir(parents=True)

        photo = _make_noisy_photo(1800, 1200)
        photo.save(sub_a / "a.jpg", format="JPEG", quality=98)
        photo.save(sub_b / "b.jpg", format="JPEG", quality=98)

        # Tiny already-compressed image to test never-bloat guard
        tiny = Image.new("RGB", (16, 16), (120, 150, 200))
        tiny_path = sub_b / "tiny.jpg"
        tiny.save(tiny_path, format="JPEG", quality=40)

        # Lock file ~$skip.docx should be ignored
        (sub_a / "~$skip.docx").write_bytes(b"lock")

        items = discover_files([root_in], recursive=True)
        self.assertEqual(len(items), 3)

        out_dir = self.tmp / "batch_out"
        results = compress_batch(items, CompressionOptions(level="balanced", output_dir=out_dir))
        self.assertEqual(len(results), 3)
        self.assertTrue((out_dir / "dept_a" / "nested" / "a.jpg").exists())
        self.assertTrue((out_dir / "dept_b" / "b.jpg").exists())
        self.assertTrue((out_dir / "dept_b" / "tiny.jpg").exists())
        self.assertLessEqual(
            (out_dir / "dept_b" / "tiny.jpg").stat().st_size,
            tiny_path.stat().st_size,
        )

        # Overwrite test
        orig_sz = (sub_a / "a.jpg").stat().st_size
        res_ow = compress_file(sub_a / "a.jpg", CompressionOptions(level="strong", overwrite=True))
        self.assertEqual(res_ow.status, "done")
        self.assertEqual(res_ow.dst, sub_a / "a.jpg")
        self.assertLess((sub_a / "a.jpg").stat().st_size, orig_sz)

    def test_07_cli_execution(self) -> None:
        cli_in = self.tmp / "cli_in"
        cli_in.mkdir()
        photo = _make_noisy_photo(2000, 1400)
        photo.save(cli_in / "cli_pic.jpg", format="JPEG", quality=98)

        pdf_src = cli_in / "cli_doc.pdf"
        jpg_buf = io.BytesIO()
        photo.save(jpg_buf, format="JPEG", quality=98)
        doc = fitz.open()
        page = doc.new_page(width=595, height=842)
        page.insert_text((40, 60), "CLI TEST")
        page.insert_image(fitz.Rect(40, 90, 540, 460), stream=jpg_buf.getvalue())
        doc.save(pdf_src)
        doc.close()

        cli_out = self.tmp / "cli_out"
        p1 = subprocess.run(
            [sys.executable, str(PROJECT_ROOT / "main.py"), str(cli_in), "-o", str(cli_out), "-l", "balanced"],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(p1.returncode, 0, p1.stdout + p1.stderr)
        self.assertTrue((cli_out / "cli_pic.jpg").exists())
        self.assertTrue((cli_out / "cli_doc.pdf").exists())

        p2 = subprocess.run(
            [sys.executable, str(PROJECT_ROOT / "main.py"), str(pdf_src), "-t", "0.3"],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(p2.returncode, 0, p2.stdout + p2.stderr)
        compressed_pdf = cli_in / "cli_doc_compressed.pdf"
        self.assertTrue(compressed_pdf.exists())
        self.assertLessEqual(compressed_pdf.stat().st_size, int(0.3 * 1024 * 1024))

    def test_08_gui_smoke(self) -> None:
        import ctypes
        import struct
        import tkinter as tk
        from ctypes import wintypes
        from gui import CompressorApp

        drop_file = self.tmp / "测试 图片.jpg"
        _make_noisy_photo(400, 300).save(drop_file, format="JPEG", quality=90)

        root = tk.Tk()
        app = CompressorApp(root)
        root.update()

        user32 = ctypes.windll.user32
        kernel32 = ctypes.windll.kernel32
        user32.GetParent.argtypes = [wintypes.HWND]
        user32.GetParent.restype = wintypes.HWND
        user32.GetWindowLongW.argtypes = [wintypes.HWND, ctypes.c_int]
        user32.GetWindowLongW.restype = ctypes.c_long
        user32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
        user32.PostMessageW.restype = wintypes.BOOL
        kernel32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
        kernel32.GlobalAlloc.restype = ctypes.c_void_p
        kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
        kernel32.GlobalLock.restype = ctypes.c_void_p
        kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]

        top_hwnd = user32.GetParent(root.winfo_id()) or root.winfo_id()
        ex_style = user32.GetWindowLongW(top_hwnd, -20)
        self.assertTrue(bool(ex_style & 0x10), "WS_EX_ACCEPTFILES not set on TkTopLevel")

        def _post_drop() -> None:
            # Trigger resize + real async PostMessageW WM_DROPFILES inside mainloop()
            root.geometry("920x640")
            payload = (str(drop_file) + "\0\0").encode("utf-16-le")
            header = struct.pack("<IiiII", 20, 20, 20, 0, 1)
            blob = header + payload
            hmem = kernel32.GlobalAlloc(0x0042, len(blob))
            ptr = kernel32.GlobalLock(hmem)
            ctypes.memmove(ptr, blob, len(blob))
            kernel32.GlobalUnlock(hmem)
            ok = user32.PostMessageW(top_hwnd, 0x0233, hmem, 0)
            self.assertTrue(ok, "PostMessageW WM_DROPFILES failed")

        root.after(100, _post_drop)
        root.after(450, app._on_close)
        root.mainloop()

        self.assertIn(drop_file.resolve(), app.iid_by_path)


if __name__ == "__main__":
    unittest.main(verbosity=2)
