"""Command-line interface for the All-in-One Office File Compressor."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from compressor import (
    PRESETS,
    CompressionOptions,
    CompressionResult,
    compress_batch,
    discover_files,
    format_size,
)


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="office-compressor",
        description="常见办公文件压缩工具（支持图片、PDF、Word、Excel、PPT，批量目录及目标大小压缩）",
    )
    parser.add_argument(
        "inputs",
        nargs="+",
        help="要压缩的文件或文件夹路径（可多个）",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="输出目录（保留文件夹层级结构；不指定则在原目录生成 *_compressed 文件）",
    )
    parser.add_argument(
        "-l",
        "--level",
        choices=list(PRESETS.keys()),
        default="balanced",
        help="压缩档位：light(轻度) / balanced(均衡, 默认) / strong(强力) / extreme(极限)",
    )
    parser.add_argument(
        "-t",
        "--target-mb",
        type=float,
        default=None,
        help="按目标大小压缩（单位 MB，例如 -t 5 表示尽量压到 5MB 以内）",
    )
    parser.add_argument(
        "--target-kb",
        type=float,
        default=None,
        help="按目标大小压缩（单位 KB，例如 --target-kb 500）",
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="覆盖原文件（谨慎使用；旧版 .doc/.xls/.ppt 默认转为新版格式并保留原文件）",
    )
    parser.add_argument(
        "--keep-legacy-ext",
        action="store_true",
        help="旧版 .doc/.xls/.ppt 压缩后保持旧扩展名（默认转为 .docx/.xlsx/.pptx 以获得更好压缩率）",
    )
    parser.add_argument(
        "--keep-metadata",
        action="store_true",
        help="保留图片 EXIF 和 PDF 元数据",
    )
    parser.add_argument(
        "--no-recursive",
        action="store_true",
        help="扫描文件夹时不递归子目录",
    )
    parser.add_argument(
        "--suffix",
        default="_compressed",
        help="原目录输出时的文件名后缀（默认 _compressed）",
    )
    parser.add_argument(
        "-j",
        "--workers",
        type=int,
        default=4,
        help="并发工作线程数（默认 4）",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = _build_parser()
    args = parser.parse_args(argv)

    target_bytes: int | None = None
    if args.target_mb is not None and args.target_kb is not None:
        parser.error("不能同时指定 --target-mb 和 --target-kb")
    if args.target_mb is not None:
        if args.target_mb <= 0:
            parser.error("--target-mb 必须大于 0")
        target_bytes = int(args.target_mb * 1024 * 1024)
    elif args.target_kb is not None:
        if args.target_kb <= 0:
            parser.error("--target-kb 必须大于 0")
        target_bytes = int(args.target_kb * 1024)

    input_paths = [Path(p) for p in args.inputs]
    items = discover_files(input_paths, recursive=not args.no_recursive)
    if not items:
        print("未找到任何受支持的文件（图片 / PDF / Word / Excel / PPT）。", file=sys.stderr)
        return 1

    opts = CompressionOptions(
        level=args.level,
        target_bytes=target_bytes,
        output_dir=args.output,
        overwrite=args.overwrite,
        suffix=args.suffix,
        keep_legacy_ext=args.keep_legacy_ext,
        keep_metadata=args.keep_metadata,
        recursive=not args.no_recursive,
        workers=max(1, args.workers),
    )

    mode_desc = (
        f"目标大小 <= {format_size(target_bytes)}"
        if target_bytes
        else f"预设档位: {PRESETS[args.level].label}"
    )
    print(f"共发现 {len(items)} 个文件 | {mode_desc}")
    print("-" * 72)

    def _on_result(res: CompressionResult) -> None:
        if res.status == "error":
            print(f"[失败] {res.src.name} -> {res.message}")
            return
        pct = res.saved_ratio * 100.0
        tag = "完成" if res.status == "done" else ("跳过" if res.status == "skipped" else "提示")
        out_name = res.dst.name if res.dst else "-"
        print(
            f"[{tag}] {res.src.name} ({format_size(res.orig_size)}) -> "
            f"{out_name} ({format_size(res.new_size)}, 节省 {pct:.1f}%) | {res.message}"
        )

    results = compress_batch(items, opts, on_result=_on_result)

    total_orig = sum(r.orig_size for r in results if r.status != "error")
    total_new = sum(r.new_size for r in results if r.status != "error")
    err_count = sum(1 for r in results if r.status == "error")
    ok_count = len(results) - err_count
    saved_total = max(0, total_orig - total_new)
    saved_pct = (saved_total / total_orig * 100.0) if total_orig > 0 else 0.0

    print("-" * 72)
    print(
        f"处理完成: 成功/跳过 {ok_count} 个，失败 {err_count} 个 | "
        f"总计 {format_size(total_orig)} -> {format_size(total_new)} "
        f"(共节省 {format_size(saved_total)}, {saved_pct:.1f}%)"
    )
    return 1 if err_count > 0 else 0


if __name__ == "__main__":
    raise SystemExit(main())
