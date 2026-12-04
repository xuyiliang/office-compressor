"""Modern OOXML (.docx/.xlsx/.pptx/.docm/.xlsm/.pptm) compression."""

from __future__ import annotations

import posixpath
import re
import shutil
import zipfile
from pathlib import Path

from .config import PresetParams
from .image_comp import compress_image_bytes

_ZIP_MAGIC = b"PK\x03\x04"
_OLE2_MAGIC = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"

_RASTER_MEDIA_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"}
_ALREADY_COMPRESSED_EXTS = {
    ".jpg",
    ".jpeg",
    ".png",
    ".webp",
    ".mp4",
    ".m4a",
    ".mp3",
    ".aac",
    ".wma",
    ".wmv",
    ".avi",
    ".mov",
}


def inspect_office_magic(path: Path) -> str:
    """Inspect magic bytes of an Office file.

    Returns one of: 'zip', 'encrypted_ooxml', 'ole2_legacy', 'unknown'.
    """
    with path.open("rb") as f:
        head = f.read(65536)

    if head.startswith(_ZIP_MAGIC):
        return "zip"
    if head.startswith(_OLE2_MAGIC):
        if "EncryptedPackage".encode("utf-16le") in head:
            return "encrypted_ooxml"
        return "ole2_legacy"
    return "unknown"


def _is_ooxml_raster_media(member_name: str) -> bool:
    """Return True if ZIP entry is a raster image in media/ or docProps/thumbnail."""
    low = member_name.lower()
    ext = posixpath.splitext(low)[1]
    if ext not in _RASTER_MEDIA_EXTS:
        return False
    return "/media/" in low or low.startswith("docprops/thumbnail.")


def _update_rels_xml(xml_bytes: bytes, rels_member: str, renamed: dict[str, str]) -> bytes:
    """Update Target attributes in a .rels file for renamed media files."""
    try:
        text = xml_bytes.decode("utf-8")
    except UnicodeDecodeError:
        return xml_bytes

    rels_dir = posixpath.dirname(rels_member)
    # Typical rels_member: ppt/slides/_rels/slide1.xml.rels -> parent package part dir is ppt/slides
    part_dir = posixpath.dirname(rels_dir) if rels_dir.endswith("_rels") else rels_dir

    changed = False
    for old_path, new_path in renamed.items():
        old_base = posixpath.basename(old_path)
        new_base = posixpath.basename(new_path)
        if old_base == new_base:
            continue

        # Build regex matching Target="...media/<old_base>" or relative target ending with old_base
        # Verify resolved path matches old_path when possible.
        pattern = re.compile(
            r'Target=(["\'])([^"\']*' + re.escape(old_base) + r')\1'
        )

        def _repl(match: re.Match[str]) -> str:
            nonlocal changed
            quote = match.group(1)
            target_val = match.group(2)
            norm_target = target_val.replace("\\", "/")
            if norm_target.startswith("/"):
                resolved = norm_target.lstrip("/")
            else:
                resolved = posixpath.normpath(posixpath.join(part_dir, norm_target))
            if resolved.lower() == old_path.lower() or norm_target.lower().endswith(
                f"media/{old_base.lower()}"
            ):
                changed = True
                updated_target = target_val[: len(target_val) - len(old_base)] + new_base
                return f"Target={quote}{updated_target}{quote}"
            return match.group(0)

        text = pattern.sub(_repl, text)

    return text.encode("utf-8") if changed else xml_bytes


def _ensure_jpeg_content_type(ct_bytes: bytes) -> bytes:
    """Ensure [Content_Types].xml declares image/jpeg for .jpg files."""
    try:
        text = ct_bytes.decode("utf-8")
    except UnicodeDecodeError:
        return ct_bytes

    if re.search(r'Extension=["\']jpg["\']', text, flags=re.IGNORECASE):
        return ct_bytes

    tag = '<Default Extension="jpg" ContentType="image/jpeg"/>'
    idx = text.rfind("</Types>")
    if idx == -1:
        return ct_bytes
    updated = text[:idx] + tag + text[idx:]
    return updated.encode("utf-8")


def compress_ooxml_file(
    src: Path,
    dst: Path,
    params: PresetParams,
    keep_metadata: bool = False,
) -> tuple[int, str]:
    """Compress embedded raster images and XML entries inside an OOXML package.

    Returns (new_size, note).
    """
    orig_size = src.stat().st_size
    dst.parent.mkdir(parents=True, exist_ok=True)
    tmp_dst = dst.with_name(f".{dst.name}.tmp{src.suffix}")

    media_optimized = 0

    with zipfile.ZipFile(src, "r") as zin:
        infos = zin.infolist()
        existing_lower = {info.filename.lower() for info in infos}
        taken_lower = set(existing_lower)

        processed_entries: dict[str, bytes] = {}
        renamed: dict[str, str] = {}

        for info in infos:
            name = info.filename
            if info.is_dir():
                continue
            raw = zin.read(name)

            if _is_ooxml_raster_media(name):
                old_ext = posixpath.splitext(name)[1].lower()
                is_thumb = name.lower().startswith("docprops/thumbnail.")
                allow_to_jpeg = params.allow_ooxml_png_to_jpg and not is_thumb

                new_bytes, new_ext = compress_image_bytes(
                    raw,
                    old_ext,
                    params,
                    keep_metadata=keep_metadata,
                    allow_to_jpeg=allow_to_jpeg,
                )

                target_name = name
                if new_ext != old_ext:
                    candidate_name = posixpath.splitext(name)[0] + new_ext
                    if candidate_name.lower() not in taken_lower:
                        taken_lower.add(candidate_name.lower())
                        renamed[name] = candidate_name
                        target_name = candidate_name
                    else:
                        # Collision with existing file in ZIP: re-compress keeping old_ext
                        new_bytes, _ = compress_image_bytes(
                            raw,
                            old_ext,
                            params,
                            keep_metadata=keep_metadata,
                            allow_to_jpeg=False,
                        )
                        target_name = name

                if len(new_bytes) < len(raw) or target_name != name:
                    media_optimized += 1
                    processed_entries[name] = new_bytes
                else:
                    processed_entries[name] = raw
            else:
                processed_entries[name] = raw

        needs_jpg_ct = any(new_p.lower().endswith(".jpg") for new_p in renamed.values())

        with zipfile.ZipFile(tmp_dst, "w") as zout:
            for info in infos:
                name = info.filename
                if info.is_dir():
                    continue
                out_name = renamed.get(name, name)
                data = processed_entries[name]

                if renamed and name.lower().endswith(".rels"):
                    data = _update_rels_xml(data, name, renamed)
                elif needs_jpg_ct and name.lower() == "[content_types].xml":
                    data = _ensure_jpeg_content_type(data)

                out_ext = posixpath.splitext(out_name)[1].lower()
                compress_type = (
                    zipfile.ZIP_STORED
                    if out_ext in _ALREADY_COMPRESSED_EXTS
                    else zipfile.ZIP_DEFLATED
                )
                zinfo = zipfile.ZipInfo(filename=out_name, date_time=info.date_time)
                zinfo.compress_type = compress_type
                zinfo.external_attr = info.external_attr
                if compress_type == zipfile.ZIP_DEFLATED:
                    zout.writestr(zinfo, data, compress_type=zipfile.ZIP_DEFLATED, compresslevel=9)
                else:
                    zout.writestr(zinfo, data, compress_type=zipfile.ZIP_STORED)

    new_size = tmp_dst.stat().st_size if tmp_dst.exists() else orig_size
    if new_size >= orig_size:
        tmp_dst.unlink(missing_ok=True)
        if src.resolve() != dst.resolve():
            shutil.copy2(src, dst)
        return orig_size, "原文档已高度压缩，保留原文件"

    tmp_dst.replace(dst)
    note = f"压缩完成（优化 {media_optimized} 个媒体文件）" if media_optimized else "文档流重新打包压缩完成"
    return new_size, note
