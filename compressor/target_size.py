"""Target-size solver for images, PDFs, and Office documents."""

from __future__ import annotations

import shutil
import tempfile
from dataclasses import replace
from pathlib import Path

from .config import (
    LEGACY_TO_MODERN_EXT,
    MICRO_PRESET,
    PRESETS,
    TARGET_PRESET_LADDER,
    CompressionOptions,
    PresetParams,
    format_size,
)
from .image_comp import compress_image_bytes
from .legacy_office_comp import convert_legacy_to_modern, convert_modern_to_legacy
from .office_comp import compress_ooxml_file
from .pdf_comp import compress_pdf_file, rasterize_pdf_file


def _copy_if_needed(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    if src.resolve() != dst.resolve():
        shutil.copy2(src, dst)


def _solve_image_target(
    src: Path,
    dst: Path,
    target_bytes: int,
    keep_metadata: bool,
) -> tuple[Path, int, str, str]:
    raw = src.read_bytes()
    ext = src.suffix.lower()
    if len(raw) <= target_bytes:
        _copy_if_needed(src, dst)
        return dst, len(raw), "skipped", "原文件已小于目标大小"

    dim_ladder = [2800, 1920, 1440, 1080, 800, 600, 420]
    best_under: bytes | None = None
    smallest_overall: bytes = raw

    if ext in (".jpg", ".jpeg", ".webp"):
        # Try highest dimension first; binary search quality in [20..88]
        for max_dim in dim_ladder:
            lo, hi = 20, 88
            dim_best_under: bytes | None = None
            while lo <= hi:
                mid = (lo + hi) // 2
                p = replace(
                    PRESETS["balanced"],
                    jpeg_quality=mid,
                    webp_quality=mid,
                    max_dim=max_dim,
                )
                cand, _ = compress_image_bytes(
                    raw, ext, p, keep_metadata=keep_metadata, allow_to_jpeg=False
                )
                if len(cand) < len(smallest_overall):
                    smallest_overall = cand
                if len(cand) <= target_bytes:
                    dim_best_under = cand
                    lo = mid + 1
                else:
                    hi = mid - 1
            if dim_best_under is not None:
                best_under = dim_best_under
                break
    else:
        # PNG / TIFF / BMP: step down palette colors and max_dim
        color_ladder = [None, 256, 128, 64, 32, 16]
        for max_dim in dim_ladder:
            for colors in color_ladder:
                p = replace(
                    PRESETS["balanced"],
                    max_dim=max_dim,
                    png_colors=colors,
                    jpeg_quality=65,
                )
                cand, _ = compress_image_bytes(
                    raw, ext, p, keep_metadata=keep_metadata, allow_to_jpeg=False
                )
                if len(cand) < len(smallest_overall):
                    smallest_overall = cand
                if len(cand) <= target_bytes:
                    best_under = cand
                    break
            if best_under is not None:
                break

    chosen = best_under if best_under is not None else smallest_overall
    dst.parent.mkdir(parents=True, exist_ok=True)
    if len(chosen) >= len(raw):
        _copy_if_needed(src, dst)
        return (
            dst,
            len(raw),
            "warning",
            f"未能压缩到目标 {format_size(target_bytes)}，已保留最小文件",
        )

    tmp_dst = dst.with_name(f".{dst.name}.tmp")
    tmp_dst.write_bytes(chosen)
    tmp_dst.replace(dst)
    if best_under is not None:
        return dst, len(chosen), "done", f"已压至目标大小以内（<= {format_size(target_bytes)}）"
    return (
        dst,
        len(chosen),
        "warning",
        f"已压至极限 {format_size(len(chosen))}，仍大于目标 {format_size(target_bytes)}",
    )


def _starting_ladder_index(orig_size: int, target_bytes: int) -> int:
    ratio = target_bytes / max(1, orig_size)
    if ratio >= 0.72:
        return 0
    if ratio >= 0.45:
        return 1
    if ratio >= 0.25:
        return 2
    return 3


def _solve_ooxml_target(
    ooxml_src: Path,
    dst: Path,
    orig_size: int,
    target_bytes: int,
    keep_metadata: bool,
) -> tuple[int, str, str]:
    """Solve target size on an OOXML file; returns (new_size, status, message)."""
    start_idx = _starting_ladder_index(orig_size, target_bytes)
    ladder = TARGET_PRESET_LADDER[start_idx:]
    if start_idx > 0:
        # Still keep balanced/light available? Only step tighter from start_idx onward,
        # except check one gentler step if start_idx hit target easily.
        pass

    with tempfile.TemporaryDirectory(prefix="office_target_") as td:
        tmp_dir = Path(td)
        best_path: Path | None = None
        best_size = orig_size

        for idx, preset in enumerate(ladder):
            cand_path = tmp_dir / f"cand_{idx}{ooxml_src.suffix}"
            size, _ = compress_ooxml_file(
                ooxml_src, cand_path, preset, keep_metadata=keep_metadata
            )
            if cand_path.exists() and size < best_size:
                best_size = size
                best_path = cand_path
            if size <= target_bytes and cand_path.exists():
                dst.parent.mkdir(parents=True, exist_ok=True)
                tmp_out = dst.with_name(f".{dst.name}.tmp")
                shutil.copy2(cand_path, tmp_out)
                tmp_out.replace(dst)
                return (
                    size,
                    "done",
                    f"已压至目标大小以内（档位：{preset.label}）",
                )

        if best_path is not None and best_size < orig_size:
            dst.parent.mkdir(parents=True, exist_ok=True)
            tmp_out = dst.with_name(f".{dst.name}.tmp")
            shutil.copy2(best_path, tmp_out)
            tmp_out.replace(dst)
            return (
                best_size,
                "warning",
                f"已压至极限 {format_size(best_size)}，仍大于目标 {format_size(target_bytes)}",
            )

    _copy_if_needed(ooxml_src, dst)
    return orig_size, "warning", f"未能进一步缩小至 {format_size(target_bytes)}"


def _solve_pdf_target(
    src: Path,
    dst: Path,
    target_bytes: int,
    keep_metadata: bool,
) -> tuple[Path, int, str, str]:
    orig_size = src.stat().st_size
    if orig_size <= target_bytes:
        _copy_if_needed(src, dst)
        return dst, orig_size, "skipped", "原文件已小于目标大小"

    start_idx = _starting_ladder_index(orig_size, target_bytes)
    ladder = TARGET_PRESET_LADDER[start_idx:]

    with tempfile.TemporaryDirectory(prefix="pdf_target_") as td:
        tmp_dir = Path(td)
        best_path: Path | None = None
        best_size = orig_size

        # Phase 1: structure-preserving PDF compression
        for idx, preset in enumerate(ladder):
            cand = tmp_dir / f"struct_{idx}.pdf"
            sz, _ = compress_pdf_file(src, cand, preset, keep_metadata=keep_metadata)
            if cand.exists() and sz < best_size:
                best_size = sz
                best_path = cand
            if sz <= target_bytes and cand.exists():
                dst.parent.mkdir(parents=True, exist_ok=True)
                tmp_out = dst.with_name(f".{dst.name}.tmp.pdf")
                shutil.copy2(cand, tmp_out)
                tmp_out.replace(dst)
                return dst, sz, "done", f"已压至目标大小以内（{preset.label}）"

        # Phase 2: progressive rasterization fallback
        rast_steps = [
            (144, 65),
            (110, 52),
            (85, 40),
            (72, 30),
            (60, 22),
        ]
        for idx, (dpi, q) in enumerate(rast_steps):
            cand = tmp_dir / f"rast_{idx}.pdf"
            sz = rasterize_pdf_file(src, cand, dpi=dpi, jpeg_quality=q, keep_metadata=keep_metadata)
            if cand.exists() and sz < best_size:
                best_size = sz
                best_path = cand
            if sz <= target_bytes and cand.exists():
                dst.parent.mkdir(parents=True, exist_ok=True)
                tmp_out = dst.with_name(f".{dst.name}.tmp.pdf")
                shutil.copy2(cand, tmp_out)
                tmp_out.replace(dst)
                return (
                    dst,
                    sz,
                    "done",
                    f"为达到目标大小，已对页面进行栅格化压缩（{dpi} DPI）",
                )

        if best_path is not None and best_size < orig_size:
            dst.parent.mkdir(parents=True, exist_ok=True)
            tmp_out = dst.with_name(f".{dst.name}.tmp.pdf")
            shutil.copy2(best_path, tmp_out)
            tmp_out.replace(dst)
            return (
                dst,
                best_size,
                "warning",
                f"已压至极限 {format_size(best_size)}，仍大于目标 {format_size(target_bytes)}",
            )

    _copy_if_needed(src, dst)
    return dst, orig_size, "warning", f"未能压缩到目标 {format_size(target_bytes)}"


def compress_to_target(
    src: Path,
    dst: Path,
    category: str,
    opts: CompressionOptions,
) -> tuple[Path, int, str, str]:
    """Compress a file trying to fit under opts.target_bytes.

    Returns (final_dst, new_size, status, message).
    """
    assert opts.target_bytes is not None and opts.target_bytes > 0
    target_bytes = opts.target_bytes
    orig_size = src.stat().st_size

    if orig_size <= target_bytes:
        _copy_if_needed(src, dst)
        return dst, orig_size, "skipped", "原文件已小于目标大小"

    if category == "image":
        return _solve_image_target(src, dst, target_bytes, opts.keep_metadata)

    if category == "pdf":
        return _solve_pdf_target(src, dst, target_bytes, opts.keep_metadata)

    if category == "office_modern":
        sz, status, msg = _solve_ooxml_target(
            src, dst, orig_size, target_bytes, opts.keep_metadata
        )
        return dst, sz, status, msg

    if category == "office_legacy":
        ext = src.suffix.lower()
        kind = {".doc": "word", ".xls": "excel", ".ppt": "ppt"}[ext]
        with tempfile.TemporaryDirectory(prefix="legacy_target_") as td:
            tmp_dir = Path(td)
            modern_src = convert_legacy_to_modern(src, tmp_dir, kind=kind)
            if not opts.keep_legacy_ext:
                sz, status, msg = _solve_ooxml_target(
                    modern_src, dst, orig_size, target_bytes, opts.keep_metadata
                )
                return dst, sz, status, f"旧版已转 {dst.suffix}；{msg}"

            modern_out = tmp_dir / f"best{LEGACY_TO_MODERN_EXT[ext]}"
            _solve_ooxml_target(
                modern_src, modern_out, orig_size, target_bytes, opts.keep_metadata
            )
            legacy_out = tmp_dir / f"best{ext}"
            convert_modern_to_legacy(modern_out, legacy_out, kind=kind)
            if legacy_out.exists() and legacy_out.stat().st_size < orig_size:
                sz = legacy_out.stat().st_size
                dst.parent.mkdir(parents=True, exist_ok=True)
                tmp_out = dst.with_name(f".{dst.name}.tmp")
                shutil.copy2(legacy_out, tmp_out)
                tmp_out.replace(dst)
                if sz <= target_bytes:
                    return dst, sz, "done", "已保持旧版格式并压至目标大小以内"
                return (
                    dst,
                    sz,
                    "warning",
                    f"旧版格式极限为 {format_size(sz)}，仍大于目标 {format_size(target_bytes)}",
                )
            _copy_if_needed(src, dst)
            return dst, orig_size, "warning", "旧版二进制格式无法达到目标大小，建议转为新版格式"

    raise ValueError(f"不支持的压缩类别: {category}")
