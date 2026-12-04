"""Image compression utilities for standalone images and embedded media."""

from __future__ import annotations

import io
import shutil
from pathlib import Path

from PIL import Image, ImageOps

from .config import PresetParams


def has_meaningful_alpha(img: Image.Image) -> bool:
    """Return True if the image has an alpha/transparency channel with non-opaque pixels."""
    if img.mode in ("RGBA", "LA", "PA"):
        alpha = img.getchannel("A")
        lo, _ = alpha.getextrema()
        return lo < 255
    if img.mode == "P" and "transparency" in img.info:
        rgba = img.convert("RGBA")
        lo, _ = rgba.getchannel("A").getextrema()
        return lo < 255
    return False


def _flatten_alpha_white(img: Image.Image) -> Image.Image:
    """Composite transparent image onto a solid white RGB background."""
    rgba = img.convert("RGBA")
    bg = Image.new("RGB", rgba.size, (255, 255, 255))
    bg.paste(rgba, mask=rgba.getchannel("A"))
    return bg


def _encode_jpeg(img: Image.Image, quality: int, exif: bytes | None) -> bytes:
    """Encode an image to optimized progressive JPEG."""
    if img.mode == "L":
        work = img
    elif img.mode in ("RGBA", "LA", "PA") or (
        img.mode == "P" and "transparency" in img.info
    ):
        work = _flatten_alpha_white(img)
    elif img.mode != "RGB":
        work = img.convert("RGB")
    else:
        work = img

    buf = io.BytesIO()
    save_kwargs: dict = {
        "format": "JPEG",
        "quality": max(10, min(95, quality)),
        "optimize": True,
        "progressive": True,
    }
    if exif:
        save_kwargs["exif"] = exif
    work.save(buf, **save_kwargs)
    return buf.getvalue()


def _encode_png(img: Image.Image, colors: int | None, meaningful_alpha: bool) -> bytes:
    """Encode PNG, choosing the smallest between lossless optimize and quantized palette."""
    candidates: list[bytes] = []

    # Lossless optimized PNG candidate
    base = img
    if base.mode == "CMYK":
        base = base.convert("RGB")
    elif base.mode == "P" and not meaningful_alpha and "transparency" not in base.info:
        pass
    elif not meaningful_alpha and base.mode in ("RGBA", "LA"):
        base = base.convert("RGB" if base.mode == "RGBA" else "L")

    buf_lossless = io.BytesIO()
    base.save(buf_lossless, format="PNG", optimize=True, compress_level=9)
    candidates.append(buf_lossless.getvalue())

    if colors is not None:
        try:
            if meaningful_alpha:
                q_src = img.convert("RGBA")
                quant = q_src.quantize(
                    colors=colors,
                    method=Image.Quantize.FASTOCTREE,
                    dither=Image.Dither.FLOYDSTEINBERG,
                )
            else:
                q_src = base.convert("RGB") if base.mode not in ("RGB", "L") else base
                if q_src.mode == "L":
                    quant = q_src.quantize(
                        colors=colors,
                        method=Image.Quantize.MEDIANCUT,
                        dither=Image.Dither.FLOYDSTEINBERG,
                    )
                else:
                    quant = q_src.quantize(
                        colors=colors,
                        method=Image.Quantize.MEDIANCUT,
                        dither=Image.Dither.FLOYDSTEINBERG,
                    )
            buf_q = io.BytesIO()
            quant.save(buf_q, format="PNG", optimize=True, compress_level=9)
            candidates.append(buf_q.getvalue())
        except Exception:
            pass

    return min(candidates, key=len)


def _encode_webp(img: Image.Image, quality: int, exif: bytes | None) -> bytes:
    """Encode image to WebP."""
    work = img
    if work.mode == "CMYK":
        work = work.convert("RGB")
    elif work.mode == "P":
        work = work.convert("RGBA" if "transparency" in work.info else "RGB")
    buf = io.BytesIO()
    kwargs: dict = {
        "format": "WEBP",
        "quality": max(10, min(95, quality)),
        "method": 6,
    }
    if exif:
        kwargs["exif"] = exif
    work.save(buf, **kwargs)
    return buf.getvalue()


def _encode_tiff(img: Image.Image) -> bytes:
    """Encode image to deflate-compressed TIFF."""
    work = img
    if work.mode == "P":
        work = work.convert("RGBA" if "transparency" in work.info else "RGB")
    buf = io.BytesIO()
    work.save(buf, format="TIFF", compression="tiff_deflate")
    return buf.getvalue()


def compress_image_bytes(
    data: bytes,
    ext: str,
    params: PresetParams,
    keep_metadata: bool = False,
    allow_to_jpeg: bool = False,
) -> tuple[bytes, str]:
    """Compress raw image bytes according to PresetParams.

    Returns (new_bytes, output_ext). Never returns output larger than input.
    """
    ext_low = ext.lower()
    if ext_low == ".jpeg":
        norm_ext = ".jpg"
    else:
        norm_ext = ext_low

    try:
        with Image.open(io.BytesIO(data)) as raw_img:
            if getattr(raw_img, "is_animated", False):
                return data, ext_low

            exif_bytes = raw_img.info.get("exif") if keep_metadata else None
            img = ImageOps.exif_transpose(raw_img)
            img.load()
    except Exception:
        return data, ext_low

    if params.max_dim > 0 and max(img.size) > params.max_dim:
        img = img.copy()
        img.thumbnail((params.max_dim, params.max_dim), Image.Resampling.LANCZOS)

    best_bytes: bytes | None = None
    best_ext = ext_low

    if norm_ext == ".jpg":
        best_bytes = _encode_jpeg(img, params.jpeg_quality, exif_bytes)
        best_ext = ext_low
    elif norm_ext == ".png":
        meaningful_alpha = has_meaningful_alpha(img)
        png_bytes = _encode_png(img, params.png_colors, meaningful_alpha)
        best_bytes = png_bytes
        best_ext = ".png"
        if allow_to_jpeg and not meaningful_alpha:
            jpg_bytes = _encode_jpeg(img, params.jpeg_quality, exif_bytes)
            if len(jpg_bytes) < int(len(png_bytes) * 0.72):
                best_bytes = jpg_bytes
                best_ext = ".jpg"
    elif norm_ext == ".webp":
        best_bytes = _encode_webp(img, params.webp_quality, exif_bytes)
        best_ext = ".webp"
    elif norm_ext in (".tif", ".tiff"):
        tiff_bytes = _encode_tiff(img)
        best_bytes = tiff_bytes
        best_ext = ext_low
        if allow_to_jpeg and not has_meaningful_alpha(img):
            jpg_bytes = _encode_jpeg(img, params.jpeg_quality, exif_bytes)
            if len(jpg_bytes) < int(len(tiff_bytes) * 0.72):
                best_bytes = jpg_bytes
                best_ext = ".jpg"
    elif norm_ext == ".bmp":
        if allow_to_jpeg:
            if has_meaningful_alpha(img):
                best_bytes = _encode_png(img, params.png_colors, True)
                best_ext = ".png"
            else:
                best_bytes = _encode_jpeg(img, params.jpeg_quality, exif_bytes)
                best_ext = ".jpg"
        else:
            buf = io.BytesIO()
            img.save(buf, format="BMP")
            best_bytes = buf.getvalue()
            best_ext = ".bmp"
    else:
        return data, ext_low

    if best_bytes is None or len(best_bytes) >= len(data):
        return data, ext_low
    return best_bytes, best_ext


def compress_image_file(
    src: Path,
    dst: Path,
    params: PresetParams,
    keep_metadata: bool = False,
) -> tuple[int, str]:
    """Compress a standalone image file from src to dst.

    Returns (new_size, note).
    """
    raw = src.read_bytes()
    new_bytes, _ = compress_image_bytes(
        raw,
        src.suffix.lower(),
        params,
        keep_metadata=keep_metadata,
        allow_to_jpeg=False,
    )
    dst.parent.mkdir(parents=True, exist_ok=True)
    if len(new_bytes) >= len(raw):
        if src.resolve() != dst.resolve():
            shutil.copy2(src, dst)
        return len(raw), "原图已高度压缩，保留原文件"

    tmp_dst = dst.with_name(f".{dst.name}.tmp")
    try:
        tmp_dst.write_bytes(new_bytes)
        tmp_dst.replace(dst)
    finally:
        if tmp_dst.exists():
            tmp_dst.unlink(missing_ok=True)
    return len(new_bytes), "压缩完成"
