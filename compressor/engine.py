"""Orchestration engine: file discovery, path resolution, dispatch, and batch execution."""

from __future__ import annotations

import threading
import time
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from pathlib import Path
from typing import Callable

from .config import (
    LEGACY_TO_MODERN_EXT,
    SUPPORTED_EXTENSIONS,
    CompressionOptions,
    CompressionResult,
    classify_extension,
)
from .image_comp import compress_image_file
from .legacy_office_comp import compress_legacy_office_file
from .office_comp import compress_ooxml_file, inspect_office_magic
from .pdf_comp import compress_pdf_file
from .target_size import compress_to_target


def discover_files(
    inputs: list[Path],
    recursive: bool = True,
) -> list[tuple[Path, Path | None]]:
    """Expand file/directory inputs into deduplicated (file_path, base_dir) pairs."""
    seen: set[Path] = set()
    items: list[tuple[Path, Path | None]] = []

    for raw_input in inputs:
        p = Path(raw_input)
        if not p.exists():
            continue
        if p.is_file():
            if p.name.startswith("~$"):
                continue
            if p.suffix.lower() in SUPPORTED_EXTENSIONS:
                rp = p.resolve()
                if rp not in seen:
                    seen.add(rp)
                    items.append((p, None))
        elif p.is_dir():
            iterator = p.rglob("*") if recursive else p.iterdir()
            for child in sorted(iterator):
                if not child.is_file() or child.name.startswith("~$"):
                    continue
                if child.suffix.lower() in SUPPORTED_EXTENSIONS:
                    rp = child.resolve()
                    if rp not in seen:
                        seen.add(rp)
                        items.append((child, p))
    return items


def resolve_output_path(
    src: Path,
    base_dir: Path | None,
    opts: CompressionOptions,
    new_ext: str | None = None,
) -> Path:
    """Determine final destination path for `src` according to options."""
    target_ext = new_ext if new_ext else src.suffix

    if opts.overwrite:
        if target_ext.lower() == src.suffix.lower():
            return src
        return src.with_suffix(target_ext)

    if opts.output_dir is not None:
        if base_dir is not None:
            try:
                rel = src.resolve().relative_to(base_dir.resolve())
            except ValueError:
                rel = Path(src.name)
            out = opts.output_dir / rel
        else:
            out = opts.output_dir / src.name
        return out.with_suffix(target_ext)

    suffix = opts.suffix if opts.suffix else "_compressed"
    candidate = src.with_name(f"{src.stem}{suffix}{target_ext}")
    if candidate.resolve() == src.resolve():
        candidate = src.with_name(f"{src.stem}_compressed{target_ext}")
    return candidate


def _effective_category_and_ext(
    src: Path,
    raw_category: str,
    opts: CompressionOptions,
) -> tuple[str, str | None]:
    """Verify office container magic bytes and determine final category & output extension."""
    ext_low = src.suffix.lower()
    if raw_category == "office_modern":
        magic = inspect_office_magic(src)
        if magic == "encrypted_ooxml":
            raise ValueError("文档已设置打开密码加密，请先解除密码后再压缩")
        if magic == "ole2_legacy":
            # Mislabeled legacy binary file (e.g., .doc saved as .docx)
            mapped_ext = {
                ".docx": ".docx",
                ".docm": ".docx",
                ".xlsx": ".xlsx",
                ".xlsm": ".xlsx",
                ".pptx": ".pptx",
                ".pptm": ".pptx",
            }.get(ext_low, ext_low)
            return "office_legacy", None if opts.keep_legacy_ext else mapped_ext
        if magic != "zip":
            raise ValueError("无效的 Office 文档格式（文件头不是标准 OOXML ZIP 结构）")
        return "office_modern", None

    if raw_category == "office_legacy":
        magic = inspect_office_magic(src)
        if magic == "zip":
            # Already an OOXML zip disguised with legacy extension
            new_ext = None if opts.keep_legacy_ext else LEGACY_TO_MODERN_EXT.get(ext_low)
            return "office_modern", new_ext
        if magic == "encrypted_ooxml":
            raise ValueError("文档已设置打开密码加密，请先解除密码后再压缩")
        if magic != "ole2_legacy":
            raise ValueError("无法识别的旧版 Office 文件结构")
        new_ext = None if opts.keep_legacy_ext else LEGACY_TO_MODERN_EXT.get(ext_low)
        return "office_legacy", new_ext

    return raw_category, None


def compress_file(
    src: Path,
    opts: CompressionOptions,
    base_dir: Path | None = None,
) -> CompressionResult:
    """Compress a single supported file and return CompressionResult."""
    t0 = time.perf_counter()
    raw_category = classify_extension(src.suffix)
    if raw_category is None:
        return CompressionResult(
            src=src,
            dst=None,
            category="unknown",
            orig_size=0,
            new_size=0,
            status="error",
            message=f"不支持的文件格式: {src.suffix}",
            elapsed_sec=0.0,
        )

    try:
        if not src.exists():
            raise FileNotFoundError(f"文件不存在: {src}")
        orig_size = src.stat().st_size
        category, new_ext = _effective_category_and_ext(src, raw_category, opts)
        dst = resolve_output_path(src, base_dir, opts, new_ext=new_ext)

        if opts.target_bytes is not None and opts.target_bytes > 0:
            final_dst, new_size, status, msg = compress_to_target(
                src, dst, category, opts
            )
            return CompressionResult(
                src=src,
                dst=final_dst,
                category=category,
                orig_size=orig_size,
                new_size=new_size,
                status=status,
                message=msg,
                elapsed_sec=time.perf_counter() - t0,
            )

        preset = opts.get_preset()
        if category == "image":
            new_size, msg = compress_image_file(
                src, dst, preset, keep_metadata=opts.keep_metadata
            )
            final_dst = dst
        elif category == "pdf":
            new_size, msg = compress_pdf_file(
                src, dst, preset, keep_metadata=opts.keep_metadata
            )
            final_dst = dst
        elif category == "office_modern":
            new_size, msg = compress_ooxml_file(
                src, dst, preset, keep_metadata=opts.keep_metadata
            )
            final_dst = dst
        elif category == "office_legacy":
            final_dst, new_size, msg = compress_legacy_office_file(
                src,
                dst,
                preset,
                keep_legacy_ext=opts.keep_legacy_ext,
                keep_metadata=opts.keep_metadata,
            )
        else:
            raise ValueError(f"未实现的处理类别: {category}")

        status = "skipped" if new_size >= orig_size and category != "office_legacy" else "done"
        return CompressionResult(
            src=src,
            dst=final_dst,
            category=category,
            orig_size=orig_size,
            new_size=new_size,
            status=status,
            message=msg,
            elapsed_sec=time.perf_counter() - t0,
        )

    except Exception as exc:
        orig = src.stat().st_size if src.exists() else 0
        return CompressionResult(
            src=src,
            dst=None,
            category=raw_category,
            orig_size=orig,
            new_size=0,
            status="error",
            message=str(exc) or exc.__class__.__name__,
            elapsed_sec=time.perf_counter() - t0,
        )


def compress_batch(
    items: list[tuple[Path, Path | None]],
    opts: CompressionOptions,
    on_start: Callable[[Path], None] | None = None,
    on_result: Callable[[CompressionResult], None] | None = None,
    cancel_event: threading.Event | None = None,
) -> list[CompressionResult]:
    """Compress a list of (file_path, base_dir) pairs using a bounded thread pool."""
    if not items:
        return []

    max_workers = max(1, min(opts.workers, len(items)))
    results: list[CompressionResult] = []
    pending = iter(items)

    with ThreadPoolExecutor(max_workers=max_workers) as pool:
        in_flight: dict = {}

        def _submit_next() -> bool:
            if cancel_event is not None and cancel_event.is_set():
                return False
            try:
                src, base_dir = next(pending)
            except StopIteration:
                return False
            if on_start is not None:
                on_start(src)
            fut = pool.submit(compress_file, src, opts, base_dir)
            in_flight[fut] = src
            return True

        for _ in range(max_workers):
            if not _submit_next():
                break

        while in_flight:
            done, _ = wait(in_flight.keys(), return_when=FIRST_COMPLETED)
            for fut in done:
                in_flight.pop(fut)
                res = fut.result()
                results.append(res)
                if on_result is not None:
                    on_result(res)
                _submit_next()

    return results
