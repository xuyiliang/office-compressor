"""All-in-One Office File Compressor core package."""

from .config import (
    CATEGORY_LABELS,
    PRESETS,
    SUPPORTED_EXTENSIONS,
    CompressionOptions,
    CompressionResult,
    PresetParams,
    classify_extension,
    format_size,
)
from .engine import compress_batch, compress_file, discover_files, resolve_output_path
from .legacy_office_comp import detect_office_suite

__all__ = [
    "CATEGORY_LABELS",
    "CompressionOptions",
    "CompressionResult",
    "PRESETS",
    "PresetParams",
    "SUPPORTED_EXTENSIONS",
    "classify_extension",
    "compress_batch",
    "compress_file",
    "detect_office_suite",
    "discover_files",
    "format_size",
    "resolve_output_path",
]
