"""Legacy binary Office (.doc/.xls/.ppt) compression via local MS Office or WPS COM."""

from __future__ import annotations

import gc
import shutil
import tempfile
import threading
import winreg
from pathlib import Path

from .config import LEGACY_TO_MODERN_EXT, PresetParams
from .office_comp import compress_ooxml_file

COM_LOCK = threading.Lock()

_PROGIDS: dict[str, list[tuple[str, str]]] = {
    "word": [
        ("Word.Application", "Microsoft Word"),
        ("KWPS.Application", "WPS 文字"),
        ("WPS.Application", "WPS 文字"),
    ],
    "excel": [
        ("Excel.Application", "Microsoft Excel"),
        ("KET.Application", "WPS 表格"),
        ("ET.Application", "WPS 表格"),
    ],
    "ppt": [
        ("PowerPoint.Application", "Microsoft PowerPoint"),
        ("KWPP.Application", "WPS 演示"),
        ("WPP.Application", "WPS 演示"),
    ],
}

_EXT_TO_KIND: dict[str, str] = {
    ".doc": "word",
    ".docx": "word",
    ".xls": "excel",
    ".xlsx": "excel",
    ".ppt": "ppt",
    ".pptx": "ppt",
}


def _progid_exists(progid: str) -> bool:
    for root in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        try:
            with winreg.OpenKey(root, rf"SOFTWARE\Classes\{progid}"):
                return True
        except OSError:
            continue
    return False


def detect_office_suite() -> dict[str, str | None]:
    """Detect installed Office/WPS COM automation apps via Windows registry (fast, no launch)."""
    status: dict[str, str | None] = {}
    for kind, candidates in _PROGIDS.items():
        found: str | None = None
        for progid, label in candidates:
            if _progid_exists(progid):
                found = label
                break
        status[kind] = found
    return status


def _open_com_app(kind: str):
    """Instantiate an isolated COM application instance for `kind`."""
    import win32com.client

    last_err: Exception | None = None
    for progid, _ in _PROGIDS[kind]:
        if not _progid_exists(progid):
            continue
        try:
            return win32com.client.DispatchEx(progid)
        except Exception as exc:
            last_err = exc
    raise RuntimeError(
        f"未检测到可用的本地 Office 或 WPS（{kind}），无法处理旧版二进制格式"
    ) from last_err


def convert_legacy_to_modern(src: Path, tmp_dir: Path, kind: str | None = None) -> Path:
    """Convert .doc/.xls/.ppt to .docx/.xlsx/.pptx in tmp_dir via COM."""
    import pythoncom

    ext = src.suffix.lower()
    if kind is None:
        kind = _EXT_TO_KIND.get(ext, "")
    if kind not in _PROGIDS:
        raise ValueError(f"不支持的旧版 Office 类型: {ext}")

    modern_ext = LEGACY_TO_MODERN_EXT.get(ext, {"word": ".docx", "excel": ".xlsx", "ppt": ".pptx"}[kind])
    out_path = (tmp_dir / f"{src.stem}{modern_ext}").resolve()
    abs_src = str(src.resolve())
    abs_out = str(out_path)

    with COM_LOCK:
        pythoncom.CoInitialize()
        app = None
        doc_obj = None
        try:
            app = _open_com_app(kind)
            if kind == "word":
                try:
                    app.Visible = False
                except Exception:
                    pass
                try:
                    app.DisplayAlerts = 0
                except Exception:
                    pass
                doc_obj = app.Documents.Open(
                    abs_src,
                    ConfirmConversions=False,
                    ReadOnly=True,
                    AddToRecentFiles=False,
                )
                try:
                    doc_obj.SaveAs2(abs_out, FileFormat=16)
                except Exception:
                    doc_obj.SaveAs(abs_out, FileFormat=16)
                doc_obj.Close(False)
            elif kind == "excel":
                try:
                    app.Visible = False
                except Exception:
                    pass
                try:
                    app.DisplayAlerts = False
                except Exception:
                    pass
                doc_obj = app.Workbooks.Open(
                    abs_src,
                    UpdateLinks=0,
                    ReadOnly=True,
                    IgnoreReadOnlyRecommended=True,
                )
                doc_obj.SaveAs(abs_out, FileFormat=51)
                doc_obj.Close(False)
            elif kind == "ppt":
                try:
                    app.DisplayAlerts = 1  # ppAlertsNone
                except Exception:
                    pass
                doc_obj = app.Presentations.Open(
                    abs_src,
                    ReadOnly=True,
                    Untitled=False,
                    WithWindow=False,
                )
                doc_obj.SaveAs(abs_out, FileFormat=24)
                doc_obj.Close()
        finally:
            doc_obj = None
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass
                app = None
            gc.collect()
            pythoncom.CoUninitialize()

    if not out_path.exists():
        raise RuntimeError(f"COM 转换失败，未生成输出文件: {out_path.name}")
    return out_path


def convert_modern_to_legacy(src_modern: Path, dst_legacy: Path, kind: str) -> None:
    """Convert compressed .docx/.xlsx/.pptx back to legacy .doc/.xls/.ppt via COM."""
    import pythoncom

    abs_src = str(src_modern.resolve())
    abs_out = str(dst_legacy.resolve())
    dst_legacy.parent.mkdir(parents=True, exist_ok=True)

    with COM_LOCK:
        pythoncom.CoInitialize()
        app = None
        doc_obj = None
        try:
            app = _open_com_app(kind)
            if kind == "word":
                try:
                    app.Visible = False
                    app.DisplayAlerts = 0
                except Exception:
                    pass
                doc_obj = app.Documents.Open(
                    abs_src,
                    ConfirmConversions=False,
                    ReadOnly=True,
                    AddToRecentFiles=False,
                )
                try:
                    doc_obj.SaveAs2(abs_out, FileFormat=0)
                except Exception:
                    doc_obj.SaveAs(abs_out, FileFormat=0)
                doc_obj.Close(False)
            elif kind == "excel":
                try:
                    app.Visible = False
                    app.DisplayAlerts = False
                except Exception:
                    pass
                doc_obj = app.Workbooks.Open(abs_src, UpdateLinks=0, ReadOnly=True)
                doc_obj.SaveAs(abs_out, FileFormat=56)
                doc_obj.Close(False)
            elif kind == "ppt":
                try:
                    app.DisplayAlerts = 1
                except Exception:
                    pass
                doc_obj = app.Presentations.Open(
                    abs_src, ReadOnly=True, Untitled=False, WithWindow=False
                )
                doc_obj.SaveAs(abs_out, FileFormat=1)
                doc_obj.Close()
        finally:
            doc_obj = None
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass
                app = None
            gc.collect()
            pythoncom.CoUninitialize()


def compress_legacy_office_file(
    src: Path,
    dst: Path,
    params: PresetParams,
    keep_legacy_ext: bool = False,
    keep_metadata: bool = False,
) -> tuple[Path, int, str]:
    """Convert legacy Office file to OOXML, compress it, and write final output.

    Returns (final_dst, new_size, note).
    """
    orig_size = src.stat().st_size
    ext = src.suffix.lower()
    kind = _EXT_TO_KIND.get(ext, "word")

    with tempfile.TemporaryDirectory(prefix="office_comp_legacy_") as td:
        tmp_dir = Path(td)
        modern_src = convert_legacy_to_modern(src, tmp_dir, kind=kind)
        modern_compressed = tmp_dir / f"compressed{modern_src.suffix}"
        compress_ooxml_file(
            modern_src,
            modern_compressed,
            params,
            keep_metadata=keep_metadata,
        )

        if not keep_legacy_ext:
            dst.parent.mkdir(parents=True, exist_ok=True)
            tmp_out = dst.with_name(f".{dst.name}.tmp")
            shutil.copy2(modern_compressed, tmp_out)
            tmp_out.replace(dst)
            new_size = dst.stat().st_size
            return dst, new_size, f"旧版格式已转为 {dst.suffix} 并压缩"

        legacy_tmp = tmp_dir / f"repacked{ext}"
        convert_modern_to_legacy(modern_compressed, legacy_tmp, kind=kind)
        dst.parent.mkdir(parents=True, exist_ok=True)
        if legacy_tmp.exists() and legacy_tmp.stat().st_size < orig_size:
            tmp_out = dst.with_name(f".{dst.name}.tmp")
            shutil.copy2(legacy_tmp, tmp_out)
            tmp_out.replace(dst)
            return dst, dst.stat().st_size, "已保持旧版格式并压缩"

        if src.resolve() != dst.resolve():
            shutil.copy2(src, dst)
        return dst, orig_size, "旧版格式未能进一步缩小，建议取消勾选保留旧扩展名以转为新版格式"
