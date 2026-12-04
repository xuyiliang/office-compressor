"""Tkinter desktop GUI for the All-in-One Office File Compressor."""

from __future__ import annotations

import ctypes
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from compressor import (
    CATEGORY_LABELS,
    PRESETS,
    SUPPORTED_EXTENSIONS,
    CompressionOptions,
    CompressionResult,
    classify_extension,
    compress_batch,
    detect_office_suite,
    discover_files,
    format_size,
)

from win_dnd import attach_win32_drop


def _resource_path(rel_path: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / rel_path


def _enable_dpi_awareness() -> None:
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


class CompressorApp:
    """Main Tkinter desktop application."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("办公文件全能压缩工具")
        self.root.geometry("980x680")
        self.root.minsize(860, 580)
        self.root.configure(bg="#F4F6FA")

        ico = _resource_path("assets/app.ico")
        if ico.exists():
            try:
                self.root.iconbitmap(str(ico))
            except Exception:
                pass

        self.queue_items: dict[str, tuple[Path, Path | None]] = {}
        self.iid_by_path: dict[Path, str] = {}
        self.results_by_iid: dict[str, CompressionResult] = {}
        self.last_output_dir: Path | None = None

        self.ui_queue: queue.Queue = queue.Queue()
        self.worker_thread: threading.Thread | None = None
        self.cancel_event = threading.Event()
        self.is_running = False

        self._setup_styles()
        self._build_ui()
        self._detach_dnd = attach_win32_drop(self.root, self._on_drop_paths)
        self._poll_events()

        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _setup_styles(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:
            pass

        font_main = ("Microsoft YaHei UI", 10)
        font_bold = ("Microsoft YaHei UI", 10, "bold")
        font_small = ("Microsoft YaHei UI", 9)

        style.configure(".", font=font_main, background="#F4F6FA", foreground="#1E293B")
        style.configure("Card.TFrame", background="#FFFFFF", relief="flat")
        style.configure("Card.TLabel", background="#FFFFFF", foreground="#1E293B")
        style.configure("Muted.TLabel", background="#FFFFFF", foreground="#64748B", font=font_small)
        style.configure("Header.TFrame", background="#F4F6FA")
        style.configure("Title.TLabel", background="#F4F6FA", foreground="#0F172A", font=("Microsoft YaHei UI", 15, "bold"))
        style.configure("SubTitle.TLabel", background="#F4F6FA", foreground="#475569", font=font_small)
        style.configure("Badge.TLabel", background="#E0E7FF", foreground="#1D4ED8", font=font_small, padding=(8, 3))

        style.configure(
            "Primary.TButton",
            font=font_bold,
            background="#2563EB",
            foreground="#FFFFFF",
            borderwidth=0,
            padding=(14, 7),
        )
        style.map(
            "Primary.TButton",
            background=[("active", "#1D4ED8"), ("disabled", "#94A3B8")],
            foreground=[("disabled", "#F8FAFC")],
        )
        style.configure("TButton", padding=(10, 6))
        style.configure("Treeview", font=font_small, rowheight=28, background="#FFFFFF", fieldbackground="#FFFFFF")
        style.configure("Treeview.Heading", font=("Microsoft YaHei UI", 9, "bold"), background="#EEF2F7", foreground="#334155")
        style.configure("Card.TRadiobutton", background="#FFFFFF")
        style.configure("Card.TCheckbutton", background="#FFFFFF")

    def _build_ui(self) -> None:
        outer = ttk.Frame(self.root, padding=(16, 12, 16, 12))
        outer.pack(fill=tk.BOTH, expand=True)

        # Header
        header = ttk.Frame(outer, style="Header.TFrame")
        header.pack(fill=tk.X, pady=(0, 10))

        title_col = ttk.Frame(header, style="Header.TFrame")
        title_col.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Label(title_col, text="办公文件全能压缩工具", style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            title_col,
            text="支持图片 JPG/PNG/WebP/TIFF · PDF · Word/Excel/PPT（含旧版 .doc/.xls/.ppt）· 支持拖拽文件或文件夹到窗口任意位置",
            style="SubTitle.TLabel",
        ).pack(anchor="w", pady=(2, 0))

        suite = detect_office_suite()
        detected_apps = [v for v in suite.values() if v]
        badge_text = (
            f"本地引擎: {detected_apps[0]}"
            if detected_apps
            else "未检测到 Office/WPS（旧版 .doc/.xls/.ppt 不可用）"
        )
        ttk.Label(header, text=badge_text, style="Badge.TLabel").pack(side=tk.RIGHT, anchor="center")

        # Toolbar
        toolbar = ttk.Frame(outer, style="Header.TFrame")
        toolbar.pack(fill=tk.X, pady=(0, 8))

        self.btn_add_files = ttk.Button(toolbar, text="+ 添加文件", command=self._on_add_files)
        self.btn_add_files.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_add_dir = ttk.Button(toolbar, text="+ 添加文件夹", command=self._on_add_dir)
        self.btn_add_dir.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_remove = ttk.Button(toolbar, text="移除选中", command=self._on_remove_selected)
        self.btn_remove.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_clear = ttk.Button(toolbar, text="清空列表", command=self._on_clear)
        self.btn_clear.pack(side=tk.LEFT)

        self.lbl_count = ttk.Label(toolbar, text="队列: 0 个文件（双击行可定位输出文件）", style="SubTitle.TLabel")
        self.lbl_count.pack(side=tk.RIGHT)

        # File Queue Treeview Card
        tree_card = ttk.Frame(outer, style="Card.TFrame", padding=1)
        tree_card.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        columns = ("name", "kind", "orig", "new", "saved", "status")
        self.tree = ttk.Treeview(tree_card, columns=columns, show="headings", selectmode="extended")
        self.tree.heading("name", text="文件名称")
        self.tree.heading("kind", text="类型")
        self.tree.heading("orig", text="原始大小")
        self.tree.heading("new", text="压缩后")
        self.tree.heading("saved", text="节省")
        self.tree.heading("status", text="状态 / 说明")

        self.tree.column("name", width=270, anchor="w")
        self.tree.column("kind", width=85, anchor="center")
        self.tree.column("orig", width=90, anchor="e")
        self.tree.column("new", width=90, anchor="e")
        self.tree.column("saved", width=75, anchor="e")
        self.tree.column("status", width=280, anchor="w")

        vsb = ttk.Scrollbar(tree_card, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.tag_configure("done", foreground="#15803D")
        self.tree.tag_configure("skipped", foreground="#475569")
        self.tree.tag_configure("warning", foreground="#B45309")
        self.tree.tag_configure("error", foreground="#B91C1C")
        self.tree.tag_configure("running", foreground="#1D4ED8")

        self.tree.bind("<Double-1>", self._on_double_click_row)
        self.tree.bind("<Delete>", lambda _e: self._on_remove_selected())

        # Settings Card
        settings = ttk.Frame(outer, style="Card.TFrame", padding=(14, 12))
        settings.pack(fill=tk.X, pady=(0, 10))

        # Row 1: Compression mode
        row1 = ttk.Frame(settings, style="Card.TFrame")
        row1.pack(fill=tk.X, pady=(0, 8))

        ttk.Label(row1, text="压缩模式：", style="Card.TLabel", width=10).pack(side=tk.LEFT)
        self.comp_mode = tk.StringVar(value="preset")
        ttk.Radiobutton(
            row1, text="预设档位", variable=self.comp_mode, value="preset",
            style="Card.TRadiobutton", command=self._sync_mode_widgets
        ).pack(side=tk.LEFT, padx=(0, 6))

        self.preset_label_to_key = {v.label: k for k, v in PRESETS.items()}
        self.preset_var = tk.StringVar(value=PRESETS["balanced"].label)
        self.cmb_preset = ttk.Combobox(
            row1,
            textvariable=self.preset_var,
            values=list(self.preset_label_to_key.keys()),
            state="readonly",
            width=18,
        )
        self.cmb_preset.pack(side=tk.LEFT, padx=(0, 18))

        ttk.Radiobutton(
            row1, text="按目标大小（不超过）", variable=self.comp_mode, value="target",
            style="Card.TRadiobutton", command=self._sync_mode_widgets
        ).pack(side=tk.LEFT, padx=(0, 6))

        self.target_val_var = tk.StringVar(value="5")
        self.ent_target = ttk.Entry(row1, textvariable=self.target_val_var, width=8)
        self.ent_target.pack(side=tk.LEFT, padx=(0, 4))

        self.target_unit_var = tk.StringVar(value="MB")
        self.cmb_unit = ttk.Combobox(
            row1, textvariable=self.target_unit_var, values=["MB", "KB"], state="readonly", width=4
        )
        self.cmb_unit.pack(side=tk.LEFT)

        # Row 2: Output mode
        row2 = ttk.Frame(settings, style="Card.TFrame")
        row2.pack(fill=tk.X, pady=(0, 8))

        ttk.Label(row2, text="输出方式：", style="Card.TLabel", width=10).pack(side=tk.LEFT)
        self.out_mode = tk.StringVar(value="suffix")
        ttk.Radiobutton(
            row2, text="原目录生成 (_compressed)", variable=self.out_mode, value="suffix",
            style="Card.TRadiobutton", command=self._sync_mode_widgets
        ).pack(side=tk.LEFT, padx=(0, 12))

        ttk.Radiobutton(
            row2, text="指定文件夹（保持目录结构）", variable=self.out_mode, value="folder",
            style="Card.TRadiobutton", command=self._sync_mode_widgets
        ).pack(side=tk.LEFT, padx=(0, 6))

        self.out_dir_var = tk.StringVar(value="")
        self.ent_out_dir = ttk.Entry(row2, textvariable=self.out_dir_var, width=26)
        self.ent_out_dir.pack(side=tk.LEFT, padx=(0, 4))

        self.btn_browse_out = ttk.Button(row2, text="浏览...", command=self._on_browse_out_dir)
        self.btn_browse_out.pack(side=tk.LEFT, padx=(0, 12))

        ttk.Radiobutton(
            row2, text="覆盖原文件", variable=self.out_mode, value="overwrite",
            style="Card.TRadiobutton", command=self._sync_mode_widgets
        ).pack(side=tk.LEFT)

        # Row 3: Extra checkboxes
        row3 = ttk.Frame(settings, style="Card.TFrame")
        row3.pack(fill=tk.X)

        ttk.Label(row3, text="高级选项：", style="Card.TLabel", width=10).pack(side=tk.LEFT)
        self.convert_legacy_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            row3,
            text="旧版 Office (.doc/.xls/.ppt) 转为新版格式压缩（压缩率更高）",
            variable=self.convert_legacy_var,
            style="Card.TCheckbutton",
        ).pack(side=tk.LEFT, padx=(0, 18))

        self.keep_meta_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            row3,
            text="保留图片/PDF 元数据",
            variable=self.keep_meta_var,
            style="Card.TCheckbutton",
        ).pack(side=tk.LEFT)

        self._sync_mode_widgets()

        # Footer
        footer = ttk.Frame(outer, style="Header.TFrame")
        footer.pack(fill=tk.X)

        left_foot = ttk.Frame(footer, style="Header.TFrame")
        left_foot.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 12))

        self.progress_var = tk.DoubleVar(value=0.0)
        self.progress = ttk.Progressbar(left_foot, variable=self.progress_var, maximum=100)
        self.progress.pack(fill=tk.X, pady=(0, 4))

        self.lbl_summary = ttk.Label(left_foot, text="就绪：请添加或拖入需要压缩的文件 / 文件夹", style="SubTitle.TLabel")
        self.lbl_summary.pack(anchor="w")

        btn_foot = ttk.Frame(footer, style="Header.TFrame")
        btn_foot.pack(side=tk.RIGHT)

        self.btn_open_out = ttk.Button(
            btn_foot, text="打开输出位置", command=self._on_open_output, state=tk.DISABLED
        )
        self.btn_open_out.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_stop = ttk.Button(
            btn_foot, text="停止", command=self._on_stop, state=tk.DISABLED
        )
        self.btn_stop.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_start = ttk.Button(
            btn_foot, text="开始压缩", style="Primary.TButton", command=self._on_start
        )
        self.btn_start.pack(side=tk.LEFT)

    def _sync_mode_widgets(self) -> None:
        is_preset = self.comp_mode.get() == "preset"
        self.cmb_preset.configure(state="readonly" if is_preset else "disabled")
        self.ent_target.configure(state="disabled" if is_preset else "normal")
        self.cmb_unit.configure(state="disabled" if is_preset else "readonly")

        is_folder = self.out_mode.get() == "folder"
        self.ent_out_dir.configure(state="normal" if is_folder else "disabled")
        self.btn_browse_out.configure(state="normal" if is_folder else "disabled")

    def _add_inputs(self, paths: list[Path]) -> None:
        items = discover_files(paths, recursive=True)
        added = 0
        for src, base_dir in items:
            rp = src.resolve()
            if rp in self.iid_by_path:
                continue
            cat = classify_extension(src.suffix) or "unknown"
            cat_label = CATEGORY_LABELS.get(cat, cat)
            orig_sz = src.stat().st_size if src.exists() else 0
            display_name = (
                str(src.relative_to(base_dir)) if base_dir is not None else src.name
            )
            iid = self.tree.insert(
                "",
                tk.END,
                values=(display_name, cat_label, format_size(orig_sz), "-", "-", "等待处理"),
            )
            self.queue_items[iid] = (src, base_dir)
            self.iid_by_path[rp] = iid
            added += 1

        self._update_count_label()
        if added == 0 and paths:
            messagebox.showinfo("提示", "未发现新的受支持文件（或文件已在列表中）。")

    def _update_count_label(self) -> None:
        total = len(self.queue_items)
        self.lbl_count.configure(text=f"队列: {total} 个文件（双击行可定位输出文件）")

    def _on_drop_paths(self, raw_paths: list[str]) -> None:
        if self.is_running:
            return
        paths = [Path(p) for p in raw_paths if p]
        if paths:
            self._add_inputs(paths)

    def _on_add_files(self) -> None:
        exts = " ".join(f"*{e}" for e in sorted(SUPPORTED_EXTENSIONS))
        files = filedialog.askopenfilenames(
            title="选择要压缩的文件",
            filetypes=[
                ("所有支持的办公文件", exts),
                ("图片文件", "*.jpg *.jpeg *.png *.webp *.bmp *.tif *.tiff"),
                ("PDF 文档", "*.pdf"),
                ("Office 文档", "*.docx *.xlsx *.pptx *.doc *.xls *.ppt *.docm *.xlsm *.pptm"),
                ("所有文件", "*.*"),
            ],
        )
        if files:
            self._add_inputs([Path(f) for f in files])

    def _on_add_dir(self) -> None:
        folder = filedialog.askdirectory(title="选择要批量压缩的文件夹")
        if folder:
            self._add_inputs([Path(folder)])

    def _on_remove_selected(self) -> None:
        if self.is_running:
            return
        for iid in self.tree.selection():
            pair = self.queue_items.pop(iid, None)
            if pair:
                self.iid_by_path.pop(pair[0].resolve(), None)
            self.results_by_iid.pop(iid, None)
            self.tree.delete(iid)
        self._update_count_label()

    def _on_clear(self) -> None:
        if self.is_running:
            return
        for iid in list(self.queue_items.keys()):
            self.tree.delete(iid)
        self.queue_items.clear()
        self.iid_by_path.clear()
        self.results_by_iid.clear()
        self.progress_var.set(0.0)
        self.lbl_summary.configure(text="就绪：请添加或拖入需要压缩的文件 / 文件夹")
        self._update_count_label()

    def _on_browse_out_dir(self) -> None:
        folder = filedialog.askdirectory(title="选择输出文件夹")
        if folder:
            self.out_dir_var.set(folder)

    def _on_double_click_row(self, _event) -> None:
        sel = self.tree.selection()
        if not sel:
            return
        iid = sel[0]
        res = self.results_by_iid.get(iid)
        target = res.dst if (res and res.dst and res.dst.exists()) else None
        if target is None:
            pair = self.queue_items.get(iid)
            target = pair[0] if pair and pair[0].exists() else None
        if target is not None:
            subprocess.Popen(["explorer", "/select,", str(target.resolve())])

    def _on_open_output(self) -> None:
        if self.last_output_dir and self.last_output_dir.exists():
            os.startfile(str(self.last_output_dir))

    def _build_options(self) -> CompressionOptions | None:
        target_bytes: int | None = None
        if self.comp_mode.get() == "target":
            try:
                val = float(self.target_val_var.get().strip())
                if val <= 0:
                    raise ValueError
            except ValueError:
                messagebox.showwarning("参数错误", "请输入大于 0 的目标文件大小。")
                return None
            unit = self.target_unit_var.get()
            mult = 1024 * 1024 if unit == "MB" else 1024
            target_bytes = int(val * mult)

        out_mode = self.out_mode.get()
        output_dir: Path | None = None
        overwrite = False
        if out_mode == "folder":
            raw_dir = self.out_dir_var.get().strip()
            if not raw_dir:
                messagebox.showwarning("参数错误", "请选择输出文件夹。")
                return None
            output_dir = Path(raw_dir)
        elif out_mode == "overwrite":
            if not messagebox.askyesno(
                "确认覆盖原文件",
                "已选择“覆盖原文件”，压缩成功后将直接替换原文件（不可撤销）。\n是否继续？",
                icon="warning",
            ):
                return None
            overwrite = True

        level_key = self.preset_label_to_key.get(self.preset_var.get(), "balanced")
        return CompressionOptions(
            level=level_key,
            target_bytes=target_bytes,
            output_dir=output_dir,
            overwrite=overwrite,
            keep_legacy_ext=not self.convert_legacy_var.get(),
            keep_metadata=self.keep_meta_var.get(),
            workers=4,
        )

    def _set_running_state(self, running: bool) -> None:
        self.is_running = running
        state_idle = tk.NORMAL if not running else tk.DISABLED
        self.btn_add_files.configure(state=state_idle)
        self.btn_add_dir.configure(state=state_idle)
        self.btn_remove.configure(state=state_idle)
        self.btn_clear.configure(state=state_idle)
        self.btn_start.configure(state=state_idle)
        self.btn_stop.configure(state=tk.NORMAL if running else tk.DISABLED)

    def _on_start(self) -> None:
        if not self.queue_items:
            messagebox.showinfo("提示", "请先添加需要压缩的文件或文件夹。")
            return

        opts = self._build_options()
        if opts is None:
            return

        items = list(self.queue_items.values())
        self.results_by_iid.clear()
        for iid, (src, _) in self.queue_items.items():
            vals = list(self.tree.item(iid, "values"))
            vals[3] = "-"
            vals[4] = "-"
            vals[5] = "排队中..."
            self.tree.item(iid, values=vals, tags=())

        self.progress_var.set(0.0)
        self.cancel_event.clear()
        self._set_running_state(True)
        self.lbl_summary.configure(text=f"正在压缩 {len(items)} 个文件，请稍候...")

        def _worker() -> None:
            def _on_start_item(src_path: Path) -> None:
                self.ui_queue.put(("start", src_path.resolve()))

            def _on_result_item(res: CompressionResult) -> None:
                self.ui_queue.put(("result", res))

            results = compress_batch(
                items,
                opts,
                on_start=_on_start_item,
                on_result=_on_result_item,
                cancel_event=self.cancel_event,
            )
            self.ui_queue.put(("finished", results, opts))

        self.worker_thread = threading.Thread(target=_worker, daemon=True)
        self.worker_thread.start()

    def _on_stop(self) -> None:
        if self.is_running:
            self.cancel_event.set()
            self.btn_stop.configure(state=tk.DISABLED)
            self.lbl_summary.configure(text="正在停止（等待当前正在处理的文件完成）...")

    def _poll_events(self) -> None:
        try:
            while True:
                ev = self.ui_queue.get_nowait()
                kind = ev[0]
                if kind == "start":
                    rp = ev[1]
                    iid = self.iid_by_path.get(rp)
                    if iid and self.tree.exists(iid):
                        vals = list(self.tree.item(iid, "values"))
                        vals[5] = "处理中..."
                        self.tree.item(iid, values=vals, tags=("running",))
                elif kind == "result":
                    res: CompressionResult = ev[1]
                    iid = self.iid_by_path.get(res.src.resolve())
                    if iid and self.tree.exists(iid):
                        self.results_by_iid[iid] = res
                        vals = list(self.tree.item(iid, "values"))
                        if res.status == "error":
                            vals[3] = "-"
                            vals[4] = "-"
                            vals[5] = f"失败: {res.message}"
                        else:
                            vals[3] = format_size(res.new_size)
                            vals[4] = f"-{res.saved_ratio * 100:.1f}%"
                            vals[5] = res.message
                        self.tree.item(iid, values=vals, tags=(res.status,))
                    done_n = len(self.results_by_iid)
                    total_n = max(1, len(self.queue_items))
                    self.progress_var.set(done_n / total_n * 100.0)
                elif kind == "finished":
                    results: list[CompressionResult] = ev[1]
                    opts: CompressionOptions = ev[2]
                    self._handle_finished(results, opts)
        except queue.Empty:
            pass
        self.root.after(50, self._poll_events)

    def _handle_finished(
        self, results: list[CompressionResult], opts: CompressionOptions
    ) -> None:
        self._set_running_state(False)
        total_orig = sum(r.orig_size for r in results if r.status != "error")
        total_new = sum(r.new_size for r in results if r.status != "error")
        err_cnt = sum(1 for r in results if r.status == "error")
        saved = max(0, total_orig - total_new)
        pct = (saved / total_orig * 100.0) if total_orig > 0 else 0.0

        for r in results:
            if r.dst and r.dst.exists():
                self.last_output_dir = opts.output_dir if opts.output_dir else r.dst.parent
                break
        if self.last_output_dir and self.last_output_dir.exists():
            self.btn_open_out.configure(state=tk.NORMAL)

        prefix = "已取消部分任务 | " if self.cancel_event.is_set() else "全部处理完成 | "
        self.lbl_summary.configure(
            text=(
                f"{prefix}已处理 {len(results)} 个（失败 {err_cnt} 个）"
                f" · {format_size(total_orig)} -> {format_size(total_new)}"
                f"（节省 {format_size(saved)}, {pct:.1f}%）"
            )
        )

    def _on_close(self) -> None:
        if self.is_running:
            if not messagebox.askyesno("确认退出", "压缩任务正在进行中，确定要中断并退出吗？"):
                return
            self.cancel_event.set()
        try:
            self._detach_dnd()
        except Exception:
            pass
        self.root.destroy()


def run_gui() -> None:
    """Launch the desktop GUI."""
    _enable_dpi_awareness()
    root = tk.Tk()
    CompressorApp(root)
    root.mainloop()


if __name__ == "__main__":
    run_gui()
