"""Configuration, presets, data models, and shared formatting helpers."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

IMAGE_EXTENSIONS: frozenset[str] = frozenset(
    {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}
)
PDF_EXTENSIONS: frozenset[str] = frozenset({".pdf"})
OFFICE_MODERN_EXTENSIONS: frozenset[str] = frozenset(
    {".docx", ".xlsx", ".pptx", ".docm", ".xlsm", ".pptm"}
)
OFFICE_LEGACY_EXTENSIONS: frozenset[str] = frozenset({".doc", ".xls", ".ppt"})

SUPPORTED_EXTENSIONS: frozenset[str] = (
    IMAGE_EXTENSIONS | PDF_EXTENSIONS | OFFICE_MODERN_EXTENSIONS | OFFICE_LEGACY_EXTENSIONS
)

LEGACY_TO_MODERN_EXT: dict[str, str] = {
    ".doc": ".docx",
    ".xls": ".xlsx",
    ".ppt": ".pptx",
}

CATEGORY_LABELS: dict[str, str] = {
    "image": "图片",
    "pdf": "PDF",
    "office_modern": "Office文档",
    "office_legacy": "旧版Office",
}


def classify_extension(ext: str) -> str | None:
    """Return category name for a file extension (case-insensitive), or None."""
    ext_low = ext.lower()
    if ext_low in IMAGE_EXTENSIONS:
        return "image"
    if ext_low in PDF_EXTENSIONS:
        return "pdf"
    if ext_low in OFFICE_MODERN_EXTENSIONS:
        return "office_modern"
    if ext_low in OFFICE_LEGACY_EXTENSIONS:
        return "office_legacy"
    return None


@dataclass(frozen=True)
class PresetParams:
    """Tuning parameters for a single compression strength preset."""

    name: str
    label: str
    jpeg_quality: int
    webp_quality: int
    max_dim: int
    png_colors: int | None
    pdf_dpi_cap: int
    pdf_image_quality: int
    allow_ooxml_png_to_jpg: bool


PRESETS: dict[str, PresetParams] = {
    "light": PresetParams(
        name="light",
        label="轻度（高画质）",
        jpeg_quality=85,
        webp_quality=85,
        max_dim=2800,
        png_colors=None,
        pdf_dpi_cap=220,
        pdf_image_quality=85,
        allow_ooxml_png_to_jpg=False,
    ),
    "balanced": PresetParams(
        name="balanced",
        label="均衡（推荐）",
        jpeg_quality=75,
        webp_quality=75,
        max_dim=1920,
        png_colors=256,
        pdf_dpi_cap=160,
        pdf_image_quality=72,
        allow_ooxml_png_to_jpg=True,
    ),
    "strong": PresetParams(
        name="strong",
        label="强力（明显瘦身）",
        jpeg_quality=60,
        webp_quality=60,
        max_dim=1440,
        png_colors=128,
        pdf_dpi_cap=120,
        pdf_image_quality=55,
        allow_ooxml_png_to_jpg=True,
    ),
    "extreme": PresetParams(
        name="extreme",
        label="极限（最小体积）",
        jpeg_quality=42,
        webp_quality=42,
        max_dim=1024,
        png_colors=64,
        pdf_dpi_cap=96,
        pdf_image_quality=38,
        allow_ooxml_png_to_jpg=True,
    ),
}

ULTRA_PRESET = PresetParams(
    name="_ultra",
    label="超极限",
    jpeg_quality=28,
    webp_quality=28,
    max_dim=768,
    png_colors=32,
    pdf_dpi_cap=72,
    pdf_image_quality=26,
    allow_ooxml_png_to_jpg=True,
)

MICRO_PRESET = PresetParams(
    name="_micro",
    label="微缩",
    jpeg_quality=20,
    webp_quality=20,
    max_dim=540,
    png_colors=24,
    pdf_dpi_cap=60,
    pdf_image_quality=20,
    allow_ooxml_png_to_jpg=True,
)

TARGET_PRESET_LADDER: list[PresetParams] = [
    PRESETS["light"],
    PRESETS["balanced"],
    PRESETS["strong"],
    PRESETS["extreme"],
    ULTRA_PRESET,
    MICRO_PRESET,
]


@dataclass
class CompressionOptions:
    """Options controlling compression behavior and output placement."""

    level: str = "balanced"
    target_bytes: int | None = None
    output_dir: Path | None = None
    overwrite: bool = False
    suffix: str = "_compressed"
    keep_legacy_ext: bool = False
    keep_metadata: bool = False
    recursive: bool = True
    workers: int = 4

    def get_preset(self) -> PresetParams:
        """Return PresetParams for the configured level."""
        return PRESETS.get(self.level, PRESETS["balanced"])


@dataclass
class CompressionResult:
    """Outcome of compressing a single file."""

    src: Path
    dst: Path | None
    category: str
    orig_size: int
    new_size: int
    status: str  # "done" | "skipped" | "warning" | "error"
    message: str
    elapsed_sec: float = 0.0

    @property
    def saved_bytes(self) -> int:
        if self.orig_size <= 0 or self.new_size <= 0:
            return 0
        return max(0, self.orig_size - self.new_size)

    @property
    def saved_ratio(self) -> float:
        if self.orig_size <= 0 or self.new_size <= 0:
            return 0.0
        return max(0.0, (self.orig_size - self.new_size) / self.orig_size)


def format_size(num_bytes: int) -> str:
    """Format byte count into human-readable units."""
    if num_bytes < 0:
        return "0 B"
    units = ("B", "KB", "MB", "GB")
    val = float(num_bytes)
    for unit in units:
        if val < 1024.0 or unit == units[-1]:
            if unit == "B":
                return f"{int(val)} B"
            return f"{val:.2f} {unit}"
        val /= 1024.0
    return f"{num_bytes} B"
