"""PDF compression using PyMuPDF (structure-preserving + optional rasterize fallback)."""

from __future__ import annotations

import io
import shutil
from pathlib import Path

import fitz
from PIL import Image

from .config import PresetParams
from .image_comp import compress_image_bytes


def _reencode_opaque_image(
    doc: fitz.Document,
    xref: int,
    orig_bytes: bytes,
    params: PresetParams,
) -> bytes | None:
    """Re-encode an opaque PDF image xref as downscaled JPEG if smaller."""
    img: Image.Image | None = None
    try:
        with Image.open(io.BytesIO(orig_bytes)) as opened:
            img = opened.copy()
    except Exception:
        pix = fitz.Pixmap(doc, xref)
        try:
            if pix.n - pix.alpha > 3:
                pix = fitz.Pixmap(fitz.csRGB, pix)
            mode = "L" if pix.n == 1 else "RGB"
            img = Image.frombytes(mode, (pix.width, pix.height), pix.samples)
        finally:
            pix = None

    if img is None:
        return None

    if params.max_dim > 0 and max(img.size) > params.max_dim:
        img.thumbnail((params.max_dim, params.max_dim), Image.Resampling.LANCZOS)

    if img.mode not in ("RGB", "L"):
        img = img.convert("RGB")

    buf = io.BytesIO()
    img.save(
        buf,
        format="JPEG",
        quality=max(12, min(95, params.pdf_image_quality)),
        optimize=True,
    )
    candidate = buf.getvalue()
    if len(candidate) < int(len(orig_bytes) * 0.92):
        return candidate
    return None


def _reencode_masked_image(
    doc: fitz.Document,
    xref: int,
    smask: int,
    orig_total_bytes: int,
    params: PresetParams,
) -> bytes | None:
    """Combine image + SMask into RGBA PNG and re-compress if smaller."""
    pix_base = fitz.Pixmap(doc, xref)
    pix_mask = fitz.Pixmap(doc, smask)
    try:
        if pix_base.alpha:
            pix_rgba = pix_base
        else:
            if pix_base.colorspace is None or pix_base.colorspace.n != 3:
                pix_rgb = fitz.Pixmap(fitz.csRGB, pix_base)
            else:
                pix_rgb = pix_base
            if pix_mask.colorspace is not None and pix_mask.colorspace.n != 1:
                pix_mask_gray = fitz.Pixmap(fitz.csGRAY, pix_mask)
            else:
                pix_mask_gray = pix_mask
            pix_rgba = fitz.Pixmap(pix_rgb, pix_mask_gray)

        png_bytes = pix_rgba.tobytes("png")
    finally:
        pix_base = None
        pix_mask = None

    new_png, _ = compress_image_bytes(
        png_bytes,
        ".png",
        params,
        keep_metadata=False,
        allow_to_jpeg=False,
    )
    if len(new_png) < int(orig_total_bytes * 0.92):
        return new_png
    return None


def compress_pdf_file(
    src: Path,
    dst: Path,
    params: PresetParams,
    keep_metadata: bool = False,
) -> tuple[int, str]:
    """Compress embedded images and streams inside a PDF without losing selectable text.

    Returns (new_size, note).
    """
    orig_size = src.stat().st_size
    dst.parent.mkdir(parents=True, exist_ok=True)
    tmp_dst = dst.with_name(f".{dst.name}.tmp.pdf")

    doc = fitz.open(src)
    replaced_count = 0
    try:
        if doc.is_encrypted:
            if not doc.authenticate(""):
                raise ValueError("PDF 已加密，请先解除密码保护")

        smask_xrefs: set[int] = set()
        for page in doc:
            for info in page.get_images(full=True):
                if info[1] > 0:
                    smask_xrefs.add(info[1])

        processed_xrefs: set[int] = set()
        for page in doc:
            for info in page.get_images(full=True):
                xref = info[0]
                smask = info[1]
                if xref in processed_xrefs or xref in smask_xrefs:
                    continue
                processed_xrefs.add(xref)

                try:
                    extracted = doc.extract_image(xref)
                    if not extracted:
                        continue
                    orig_bytes = extracted.get("image", b"")
                    w = int(extracted.get("width", 0))
                    h = int(extracted.get("height", 0))
                    if (w < 64 and h < 64) or len(orig_bytes) < 8192:
                        continue

                    if smask == 0:
                        new_stream = _reencode_opaque_image(doc, xref, orig_bytes, params)
                    else:
                        mask_info = doc.extract_image(smask) or {}
                        mask_len = len(mask_info.get("image", b""))
                        new_stream = _reencode_masked_image(
                            doc, xref, smask, len(orig_bytes) + mask_len, params
                        )

                    if new_stream:
                        page.replace_image(xref, stream=new_stream)
                        replaced_count += 1
                except Exception:
                    continue

        if not keep_metadata:
            try:
                doc.set_metadata({})
                doc.del_xml_metadata()
            except Exception:
                pass

        doc.save(
            tmp_dst,
            garbage=4,
            deflate=True,
            deflate_images=True,
            deflate_fonts=True,
            clean=True,
        )
    finally:
        doc.close()

    new_size = tmp_dst.stat().st_size if tmp_dst.exists() else orig_size
    if new_size >= orig_size:
        tmp_dst.unlink(missing_ok=True)
        if src.resolve() != dst.resolve():
            shutil.copy2(src, dst)
        return orig_size, "原 PDF 已高度压缩，保留原文件"

    tmp_dst.replace(dst)
    note = f"压缩完成（优化 {replaced_count} 张图片）" if replaced_count else "结构优化与流压缩完成"
    return new_size, note


def rasterize_pdf_file(
    src: Path,
    dst: Path,
    dpi: int,
    jpeg_quality: int,
    keep_metadata: bool = False,
) -> int:
    """Rasterize every PDF page to JPEG images at `dpi` for strict target-size fallback."""
    dst.parent.mkdir(parents=True, exist_ok=True)
    tmp_dst = dst.with_name(f".{dst.name}.rast.pdf")

    src_doc = fitz.open(src)
    out_doc = fitz.open()
    try:
        if src_doc.is_encrypted and not src_doc.authenticate(""):
            raise ValueError("PDF 已加密，请先解除密码保护")

        scale = dpi / 72.0
        matrix = fitz.Matrix(scale, scale)
        for page in src_doc:
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=max(15, min(90, jpeg_quality)), optimize=True)
            new_page = out_doc.new_page(width=page.rect.width, height=page.rect.height)
            new_page.insert_image(new_page.rect, stream=buf.getvalue())

        if keep_metadata:
            try:
                out_doc.set_metadata(src_doc.metadata or {})
            except Exception:
                pass

        out_doc.save(tmp_dst, garbage=4, deflate=True, clean=True)
    finally:
        out_doc.close()
        src_doc.close()

    size = tmp_dst.stat().st_size
    tmp_dst.replace(dst)
    return size
