"""Tkinter 主窗口：可视化选择书签并写入 WPS 超链接。

交互流程：
1. 在 WPS 表格中选中要放链接的单元格；
2. 在本工具中选择目标工作簿（已打开的会自动列出，也可浏览本地文件）→ 工作表 →
   单元格 / 定义名称；
3. 实时预览书签地址与 HYPERLINK 公式，点击“插入到当前单元格”即可。

离线模式（未连接 WPS）下界面依然可用：可以浏览 .xlsx 文件、预览并把地址/公式
复制到剪贴板，再手工粘贴到 WPS。
"""

from __future__ import annotations

import sys
import time
import tkinter as tk
import tkinter.font as tkfont
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any

from ..config import APP_TITLE, APP_VERSION, MODE_CHOICES
from ..core.address import normalize_cell
from ..core.models import (
    BookMeta,
    BookRef,
    LinkOptions,
    LinkSpec,
    SheetInfo,
)
from ..core.workbook_reader import WorkbookReadError
from ..infra.com_bridge import BridgeError, WpsBridge
from ..services.link_service import LinkService, ServiceError

_FONT_CANDIDATES = (
    "Microsoft YaHei UI",
    "Microsoft YaHei",
    "PingFang SC",
    "Noto Sans CJK SC",
    "Noto Sans CJK JP",
    "WenQuanYi Micro Hei",
    "SimHei",
    "Arial Unicode MS",
)

_METHOD_NAMES = {
    "hyperlink": "超链接对象",
    "formula": "HYPERLINK 公式",
    "text": "地址文本",
}


def _pick_font(root: tk.Tk) -> str:
    """挑选一个系统里存在且适合显示中文的字体族。"""

    families = set(tkfont.families(root))
    for candidate in _FONT_CANDIDATES:
        if candidate in families:
            return candidate
    return "TkDefaultFont"


def _setup_fonts(root: tk.Tk, family: str) -> None:
    """统一 Tk 命名字体，避免 ttk 控件里中英文混排时字重/字号不一致。"""

    if family == "TkDefaultFont":
        return
    for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
        try:
            tkfont.nametofont(name).configure(family=family, size=10)
        except tk.TclError:
            pass


class CatalogDialog(tk.Toplevel):
    """批量生成目录的模态对话框。

    Attributes:
        result: 点击“确定”后为 ``(选中的工作表名列表, 每个分表的定位单元格)``；
            取消或关闭窗口时为 ``None``。
    """

    def __init__(
        self,
        parent: tk.Misc,
        sheet_names: list[str],
        default_cell: str,
        start_hint: str,
    ) -> None:
        super().__init__(parent)
        self.title("批量生成目录")
        self.result: tuple[list[str], str] | None = None
        self._check_vars: list[tuple[str, tk.BooleanVar]] = []
        self._cell_var = tk.StringVar(value=default_cell or "A1")

        self._build_ui(sheet_names, start_hint)
        self.transient(parent)
        self.resizable(False, False)
        self.protocol("WM_DELETE_WINDOW", self._on_cancel)
        self.bind("<Escape>", lambda _e: self._on_cancel())
        self.bind("<Return>", lambda _e: self._on_ok())
        self._center(parent)
        self.grab_set()
        self.wait_window(self)

    def _build_ui(self, sheet_names: list[str], start_hint: str) -> None:
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)

        ttk.Label(body, text="选择要生成目录的工作表（按列表顺序从上到下写入）：").pack(anchor="w")

        select_row = ttk.Frame(body)
        select_row.pack(fill="x", pady=(6, 4))
        ttk.Button(select_row, text="全选", width=6, command=lambda: self._set_all(True)).pack(
            side="left"
        )
        ttk.Button(select_row, text="全不选", width=7, command=lambda: self._set_all(False)).pack(
            side="left", padx=(6, 0)
        )

        list_height = min(260, max(64, 26 * len(sheet_names) + 8))
        wrap = ttk.Frame(body, relief="solid", borderwidth=1)
        wrap.pack(fill="both", expand=True)

        try:
            bg = ttk.Style(self).lookup("TFrame", "background") or "#f0f0f0"
        except Exception:
            bg = "#f0f0f0"
        canvas = tk.Canvas(wrap, height=list_height, width=380, highlightthickness=0, background=bg)
        scrollbar = ttk.Scrollbar(wrap, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        def on_mouse_wheel(event: tk.Event) -> None:
            # Windows/macOS 滚轮：delta 为正表示向上滚
            canvas.yview_scroll(-1 if event.delta > 0 else 1, "units")

        canvas.bind("<MouseWheel>", on_mouse_wheel)
        inner.bind("<MouseWheel>", on_mouse_wheel)
        for name in sheet_names:
            var = tk.BooleanVar(value=True)
            self._check_vars.append((name, var))
            check = ttk.Checkbutton(inner, text=name, variable=var)
            check.pack(anchor="w", padx=8, pady=2)
            check.bind("<MouseWheel>", on_mouse_wheel)

        cell_row = ttk.Frame(body)
        cell_row.pack(fill="x", pady=(10, 0))
        ttk.Label(cell_row, text="每个分表定位到：").pack(side="left")
        ttk.Entry(cell_row, textvariable=self._cell_var, width=10).pack(side="left", padx=(6, 0))
        ttk.Label(cell_row, text="（例如 A1）", style="Hint.TLabel").pack(side="left", padx=(6, 0))

        ttk.Label(
            body,
            text=f"写入起点：{start_hint}。将向下逐行写入，显示文本为工作表名。",
            style="Hint.TLabel",
            wraplength=430,
        ).pack(anchor="w", pady=(8, 0))

        footer = ttk.Frame(body)
        footer.pack(fill="x", pady=(12, 0))
        ttk.Button(footer, text="取消", command=self._on_cancel).pack(side="right")
        ttk.Button(footer, text="确定", style="Primary.TButton", command=self._on_ok).pack(
            side="right", padx=(0, 8)
        )

    def _center(self, parent: tk.Misc) -> None:
        self.update_idletasks()
        try:
            px, py = parent.winfo_rootx(), parent.winfo_rooty()
            pw, ph = parent.winfo_width(), parent.winfo_height()
            w, h = self.winfo_width(), self.winfo_height()
            self.geometry(f"+{px + max(0, (pw - w) // 2)}+{py + max(0, (ph - h) // 2)}")
        except Exception:
            pass

    def _set_all(self, value: bool) -> None:
        for _name, var in self._check_vars:
            var.set(value)

    def _on_cancel(self) -> None:
        self.result = None
        self.destroy()

    def _on_ok(self) -> None:
        names = [name for name, var in self._check_vars if var.get()]
        if not names:
            messagebox.showwarning("未选择工作表", "请至少勾选一个工作表。", parent=self)
            return
        try:
            cell_ref = normalize_cell(self._cell_var.get() or "A1")
        except ValueError as exc:
            messagebox.showwarning("单元格地址有误", str(exc), parent=self)
            return
        self.result = (names, cell_ref)
        self.destroy()


class MainWindow:
    """主窗口控制器（负责界面状态与事件编排）。"""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.service = LinkService(WpsBridge())

        self._books: dict[str, BookRef] = {}
        self._file_books: dict[str, BookRef] = {}
        self._meta: BookMeta | None = None
        self._sheet_map: dict[str, SheetInfo] = {}
        self._suspend = False
        self._last_cell_poll = 0.0

        self.font_family = _pick_font(root)
        _setup_fonts(root, self.font_family)

        self._create_vars()
        self._configure_window()
        self._build_ui()
        self._bind_events()
        self._sync_target_inputs()

        self.root.after(120, self._startup)

    # ------------------------------------------------------------------ 初始化
    def _create_vars(self) -> None:
        self.book_var = tk.StringVar()
        self.sheet_var = tk.StringVar()
        self.target_kind_var = tk.StringVar(value="cell")
        self.cell_var = tk.StringVar(value="A1")
        self.name_var = tk.StringVar()
        self.display_var = tk.StringVar()
        self.flavor_var = tk.StringVar(value="wps")
        self.ext_var = tk.BooleanVar(value=True)
        self.abs_var = tk.BooleanVar(value=False)
        self.addr_var = tk.StringVar()
        self.formula_var = tk.StringVar()
        self.mode_var = tk.StringVar(value=MODE_CHOICES[0][1])

    def _configure_window(self) -> None:
        self.root.title(f"{APP_TITLE} v{APP_VERSION}")
        self.root.geometry("700x775")
        self.root.minsize(680, 735)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

        style = ttk.Style(self.root)
        if sys.platform != "win32" and "clam" in style.theme_names():
            style.theme_use("clam")

        family = self.font_family
        style.configure("Title.TLabel", font=(family, 15, "bold"))
        style.configure("Sub.TLabel", foreground="#5c6370")
        style.configure("Hint.TLabel", foreground="#7a7f87")
        style.configure("Error.TLabel", foreground="#c0392b")
        style.configure("Primary.TButton", font=(family, 10, "bold"), padding=(12, 5))
        style.configure("Preview.TEntry", foreground="#0b5394", fieldbackground="#f5f7fa")
        style.configure("TLabelframe.Label", font=(family, 10, "bold"))
        style.configure("OK.TLabel", foreground="#1a7f37", font=(family, 10, "bold"))

    def _build_ui(self) -> None:
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

        outer = ttk.Frame(self.root, padding=(14, 12, 14, 10))
        outer.grid(row=0, column=0, sticky="nsew")
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(3, weight=1)

        self._build_header(outer)
        self._build_target_section(outer)
        self._build_action_section(outer)
        self._build_log_section(outer)

    def _build_header(self, parent: ttk.Frame) -> None:
        header = ttk.Frame(parent)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        header.columnconfigure(0, weight=1)

        ttk.Label(header, text=APP_TITLE, style="Title.TLabel").grid(row=0, column=0, sticky="w")
        self.status_label = ttk.Label(header, text="正在检测 WPS…", style="Hint.TLabel")
        self.status_label.grid(row=0, column=1, sticky="e", padx=(8, 0))
        self.refresh_btn = ttk.Button(
            header, text="刷新连接", width=9, command=self._on_refresh_clicked
        )
        self.refresh_btn.grid(row=0, column=2, sticky="e", padx=(8, 0))

        ttk.Label(
            header,
            text="在 WPS 中选定单元格 → 选择目标分表 → 一键插入可点击的书签链接",
            style="Sub.TLabel",
        ).grid(row=1, column=0, columnspan=3, sticky="w", pady=(2, 0))

    def _build_target_section(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(parent, text="① 目标书签（想跳转到哪里）", padding=(12, 10))
        frame.grid(row=1, column=0, sticky="ew")
        frame.columnconfigure(1, weight=1)

        # 工作簿
        ttk.Label(frame, text="工作簿").grid(row=0, column=0, sticky="w", pady=4)
        self.book_cb = ttk.Combobox(frame, textvariable=self.book_var, state="readonly")
        self.book_cb.grid(row=0, column=1, sticky="ew", padx=(8, 8), pady=4)
        ttk.Button(frame, text="浏览文件…", command=self._on_browse).grid(
            row=0, column=2, sticky="e", pady=4
        )

        # 工作表
        ttk.Label(frame, text="工作表").grid(row=1, column=0, sticky="w", pady=4)
        self.sheet_cb = ttk.Combobox(frame, textvariable=self.sheet_var, state="readonly")
        self.sheet_cb.grid(row=1, column=1, sticky="ew", padx=(8, 8), pady=4)
        self.sheet_meta_label = ttk.Label(frame, text="", style="Hint.TLabel")
        self.sheet_meta_label.grid(row=1, column=2, sticky="w", pady=4)

        # 定位到
        ttk.Label(frame, text="定位到").grid(row=2, column=0, sticky="w", pady=4)
        loc = ttk.Frame(frame)
        loc.grid(row=2, column=1, columnspan=2, sticky="ew", padx=(8, 0), pady=4)
        loc.columnconfigure(3, weight=1)
        self.rb_cell = ttk.Radiobutton(
            loc, text="单元格", value="cell", variable=self.target_kind_var
        )
        self.rb_cell.grid(row=0, column=0, sticky="w")
        self.cell_entry = ttk.Entry(loc, textvariable=self.cell_var, width=8)
        self.cell_entry.grid(row=0, column=1, sticky="w", padx=(6, 18))
        self.rb_name = ttk.Radiobutton(
            loc, text="定义名称", value="name", variable=self.target_kind_var
        )
        self.rb_name.grid(row=0, column=2, sticky="w")
        self.name_cb = ttk.Combobox(loc, textvariable=self.name_var, width=16)
        self.name_cb.grid(row=0, column=3, sticky="ew", padx=(6, 0))

        # 显示文本
        ttk.Label(frame, text="显示文本").grid(row=3, column=0, sticky="w", pady=4)
        self.text_entry = ttk.Entry(frame, textvariable=self.display_var)
        self.text_entry.grid(row=3, column=1, sticky="ew", padx=(8, 8), pady=4)
        ttk.Label(frame, text="留空 = 工作表!单元格", style="Hint.TLabel").grid(
            row=3, column=2, sticky="w", pady=4
        )

        # 地址格式
        ttk.Label(frame, text="地址格式").grid(row=4, column=0, sticky="w", pady=4)
        fmt = ttk.Frame(frame)
        fmt.grid(row=4, column=1, columnspan=2, sticky="ew", padx=(8, 0), pady=4)
        ttk.Radiobutton(fmt, text="WPS 地址", value="wps", variable=self.flavor_var).pack(
            side="left"
        )
        ttk.Radiobutton(fmt, text="Excel 地址", value="excel", variable=self.flavor_var).pack(
            side="left", padx=(12, 0)
        )
        ttk.Checkbutton(fmt, text="含扩展名", variable=self.ext_var).pack(side="left", padx=(18, 0))
        ttk.Checkbutton(fmt, text="完整路径", variable=self.abs_var).pack(side="left", padx=(10, 0))

        # 书签地址预览
        ttk.Label(frame, text="书签地址").grid(row=5, column=0, sticky="w", pady=4)
        self.addr_entry = ttk.Entry(
            frame,
            textvariable=self.addr_var,
            state="readonly",
            style="Preview.TEntry",
        )
        self.addr_entry.grid(row=5, column=1, sticky="ew", padx=(8, 8), pady=4)
        ttk.Button(frame, text="复制", width=6, command=self._copy_address).grid(
            row=5, column=2, sticky="e", pady=4
        )

        # HYPERLINK 公式预览
        ttk.Label(frame, text="HYPERLINK").grid(row=6, column=0, sticky="w", pady=4)
        self.formula_entry = ttk.Entry(
            frame,
            textvariable=self.formula_var,
            state="readonly",
            style="Preview.TEntry",
        )
        self.formula_entry.grid(row=6, column=1, sticky="ew", padx=(8, 8), pady=4)
        ttk.Button(frame, text="复制", width=6, command=self._copy_formula).grid(
            row=6, column=2, sticky="e", pady=4
        )

        self.preview_msg = ttk.Label(frame, text="", style="Hint.TLabel")
        self.preview_msg.grid(row=7, column=1, columnspan=2, sticky="w", padx=(8, 0), pady=(0, 2))

    def _build_action_section(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(parent, text="② 插入到 WPS 当前单元格", padding=(12, 10))
        frame.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        frame.columnconfigure(1, weight=1)

        ttk.Label(frame, text="写入方式").grid(row=0, column=0, sticky="w")
        self.mode_cb = ttk.Combobox(
            frame,
            textvariable=self.mode_var,
            state="readonly",
            values=[label for _value, label in MODE_CHOICES],
            width=16,
        )
        self.mode_cb.grid(row=0, column=1, sticky="w", padx=(8, 12))
        self.insert_btn = ttk.Button(
            frame,
            text="插入到当前单元格",
            style="Primary.TButton",
            command=self._on_insert,
        )
        self.insert_btn.grid(row=0, column=2, sticky="e")

        self.active_cell_label = ttk.Label(frame, text="当前单元格：—", style="Hint.TLabel")
        self.active_cell_label.grid(row=1, column=0, columnspan=2, sticky="w", pady=(8, 0))

        batch = ttk.Frame(frame)
        batch.grid(row=1, column=2, sticky="e", pady=(8, 0))
        self.catalog_btn = ttk.Button(batch, text="批量生成目录…", command=self._on_catalog)
        self.catalog_btn.pack(side="left")
        self.match_btn = ttk.Button(
            batch, text="匹配选区文本", command=self._on_match, state="disabled"
        )
        self.match_btn.pack(side="left", padx=(8, 0))

        ttk.Label(
            frame,
            text="自动方式：先写超链接对象，失败回退 HYPERLINK 公式；切回本窗口会刷新当前单元格。",
            style="Hint.TLabel",
            wraplength=640,
        ).grid(row=2, column=0, columnspan=3, sticky="w", pady=(8, 0))

    def _build_log_section(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(parent, text="运行日志", padding=(8, 6))
        frame.grid(row=3, column=0, sticky="nsew", pady=(10, 0))
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)

        self.log_text = tk.Text(
            frame,
            height=5,
            wrap="word",
            state="disabled",
            relief="flat",
            background="#f6f7f9",
            foreground="#333333",
            font=(self.font_family, 9),
            padx=8,
            pady=6,
        )
        self.log_text.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(frame, orient="vertical", command=self.log_text.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        self.log_text.configure(yscrollcommand=scroll.set)

    def _bind_events(self) -> None:
        self.book_cb.bind("<<ComboboxSelected>>", self._on_book_selected)
        self.sheet_cb.bind("<<ComboboxSelected>>", self._on_sheet_selected)

        # 所有会影响预览的变量统一走 trace，避免漏绑某个控件事件
        for var in (
            self.cell_var,
            self.name_var,
            self.display_var,
            self.flavor_var,
            self.ext_var,
            self.abs_var,
        ):
            var.trace_add("write", lambda *_args: self._refresh_preview())
        self.target_kind_var.trace_add("write", lambda *_args: self._on_target_kind_changed())

        # 窗口重新获得焦点时同步 WPS 的当前单元格（内部有 0.4s 节流）
        self.root.bind("<FocusIn>", self._on_focus_in)

    # ------------------------------------------------------------------ 启动与连接
    def _startup(self) -> None:
        self._log(f"启动完成（v{APP_VERSION}）。")
        self._connect_and_refresh(initial=True)

    def _on_refresh_clicked(self) -> None:
        self._connect_and_refresh(initial=False)

    def _connect_and_refresh(self, *, initial: bool = False) -> None:
        was_connected = self.service.connected
        ok = self.service.connect()
        self._sync_connection_ui(ok)
        if ok:
            app_name = self.service.app_name or "WPS 表格"
            self.status_label.configure(text=f"● 已连接：{app_name}", style="OK.TLabel")
            if not was_connected or not initial:
                self._log(f"已连接 {app_name}（{self.service.progid}）。")
        else:
            self.status_label.configure(text="○ 未连接 WPS（离线模式）", style="Hint.TLabel")
            if initial or was_connected:
                self._log(
                    "未检测到正在运行的 WPS 表格。离线模式仍可浏览 .xlsx 文件、"
                    "生成并复制书签地址/公式；在 WPS 中打开工作簿后点击『刷新连接』。"
                )
        self._reload_books(keep_selection=True)
        if ok and not self._books:
            self._log("已连接，但 WPS 中尚未打开任何工作簿，请先在 WPS 中打开目标工作簿。")
        self._refresh_active_cell(force=True)

    def _sync_connection_ui(self, connected: bool) -> None:
        self.match_btn.configure(state="normal" if connected else "disabled")

    # ------------------------------------------------------------------ 工作簿/工作表
    def _reload_books(self, *, keep_selection: bool = True) -> None:
        current = self.book_var.get()
        open_books: list[BookRef] = []
        try:
            open_books = self.service.list_open_books()
        except (BridgeError, ServiceError) as exc:
            self._log(f"读取已打开的工作簿失败：{exc}")

        mapping: dict[str, BookRef] = {}
        for book in open_books:
            label = book.name + ("（当前）" if book.active else "")
            if label in mapping:
                label = f"{book.name}（{book.full_path}）"
            mapping[label] = book
        for key, book in self._file_books.items():
            label = key
            if label in mapping:
                parent_name = Path(book.full_path).parent.name or book.full_path
                label = f"{key}（{parent_name}）"
            mapping[label] = book

        self._books = mapping
        self.book_cb.configure(values=list(mapping.keys()))
        preferred = ""
        if keep_selection and current in mapping:
            preferred = current
        elif mapping:
            preferred = next((k for k, v in mapping.items() if v.active), next(iter(mapping)))
        self._suspend = True
        self.book_var.set(preferred)
        self._suspend = False
        self._on_book_selected()

    def _on_book_selected(self, _event: Any = None) -> None:
        if self._suspend:
            return
        self._suspend = True
        try:
            self._load_book_into_ui()
        finally:
            self._suspend = False
        self._refresh_preview()

    def _load_book_into_ui(self) -> None:
        book = self._current_book()
        prev_sheet = self.sheet_var.get().replace("（隐藏）", "")
        self._meta = None
        self._sheet_map = {}
        self.sheet_meta_label.configure(text="")
        if book is None:
            self.sheet_cb.configure(values=[])
            self.sheet_var.set("")
            self.name_cb.configure(values=[])
            self.name_var.set("")
            return

        try:
            meta = self.service.load_meta(book)
        except (WorkbookReadError, BridgeError, ServiceError) as exc:
            self._log(f"读取工作表失败：{exc}")
            self.sheet_cb.configure(values=[])
            self.sheet_var.set("")
            self.name_cb.configure(values=[])
            self.name_var.set("")
            return

        self._meta = meta
        labels: list[str] = []
        for sheet in meta.sheets:
            label = sheet.name if sheet.visible else f"{sheet.name}（隐藏）"
            self._sheet_map[label] = sheet
            labels.append(label)
        self.sheet_cb.configure(values=labels)
        preferred = next(
            (label for label in labels if self._sheet_map[label].name == prev_sheet),
            labels[0] if labels else "",
        )
        self.sheet_var.set(preferred)
        self.name_cb.configure(values=meta.defined_names)
        self.name_var.set(meta.defined_names[0] if meta.defined_names else "")
        self._update_sheet_meta_label()

    def _on_sheet_selected(self, _event: Any = None) -> None:
        if self._suspend:
            return
        self._update_sheet_meta_label()
        self._refresh_preview()

    def _update_sheet_meta_label(self) -> None:
        info = self._sheet_map.get(self.sheet_var.get())
        dim = ""
        if info is not None and self._meta is not None:
            dim = self._meta.dimensions.get(info.name, "")
        if dim and dim != "A1:A1":
            self.sheet_meta_label.configure(text=f"已用区域 {dim}")
        else:
            self.sheet_meta_label.configure(text="")

    def _on_browse(self) -> None:
        paths = filedialog.askopenfilenames(
            parent=self.root,
            title="选择目标工作簿",
            filetypes=[
                ("Excel 工作簿", "*.xlsx *.xlsm *.xltx *.xltm *.xls"),
                ("所有文件", "*.*"),
            ],
        )
        if not paths:
            return
        last_ref: BookRef | None = None
        for raw in paths:
            path = Path(raw)
            ref = BookRef(kind="file", name=path.name, full_path=str(path))
            self._file_books[f"[文件] {path.name}"] = ref
            last_ref = ref
        self._reload_books(keep_selection=True)
        if last_ref is not None:
            label = next((k for k, v in self._books.items() if v == last_ref), None)
            if label:
                self.book_var.set(label)
                self._on_book_selected()
        self._log(f"已添加 {len(paths)} 个本地工作簿文件作为目标。")

    # ------------------------------------------------------------------ 预览
    def _current_book(self) -> BookRef | None:
        return self._books.get(self.book_var.get())

    def _current_sheet_name(self) -> str:
        info = self._sheet_map.get(self.sheet_var.get())
        return info.name if info is not None else ""

    def _current_options(self) -> LinkOptions:
        return LinkOptions(
            flavor="excel" if self.flavor_var.get() == "excel" else "wps",
            include_extension=bool(self.ext_var.get()),
            absolute_path=bool(self.abs_var.get()),
            always_quote_sheet=True,
        )

    def _current_mode(self) -> str:
        label = self.mode_var.get()
        for value, text in MODE_CHOICES:
            if text == label:
                return value
        return "auto"

    def _on_target_kind_changed(self) -> None:
        self._sync_target_inputs()
        self._refresh_preview()

    def _sync_target_inputs(self) -> None:
        is_cell = self.target_kind_var.get() != "name"
        self.cell_entry.configure(state="normal" if is_cell else "disabled")
        self.name_cb.configure(state="disabled" if is_cell else "normal")

    def _build_spec(self) -> LinkSpec:
        """从界面状态构造 LinkSpec；不完整时抛出 ValueError（message 面向用户）。"""

        book = self._current_book()
        if book is None:
            raise ValueError("请先选择目标工作簿（已打开的工作簿，或点击『浏览文件…』）")
        kind = "name" if self.target_kind_var.get() == "name" else "cell"
        if kind == "cell":
            sheet = self._current_sheet_name()
            if not sheet:
                raise ValueError("请选择目标工作表")
            target = self.cell_var.get()
        else:
            sheet = self._current_sheet_name()
            target = self.name_var.get()
        return LinkSpec(
            book_name=book.name,
            book_path=book.full_path,
            sheet=sheet,
            target=target,
            target_kind=kind,
            display_text=self.display_var.get(),
            options=self._current_options(),
        )

    def _refresh_preview(self) -> None:
        if self._suspend:
            return
        try:
            link = self.service.prepare(self._build_spec())
        except ValueError as exc:
            self.addr_var.set("")
            self.formula_var.set("")
            self._set_preview_msg(str(exc), error=False)
            return
        self.addr_var.set(link.address)
        self.formula_var.set(link.formula)
        if self.flavor_var.get() == "excel":
            hint = "Excel 格式：适用于 Microsoft Excel；WPS 请切换到『WPS 地址』"
        else:
            hint = "WPS 地址：可粘贴到 WPS『超链接 → 地址』栏，或点击下方按钮自动写入"
        self._set_preview_msg(hint, error=False)

    def _set_preview_msg(self, text: str, *, error: bool) -> None:
        self.preview_msg.configure(text=text, style="Error.TLabel" if error else "Hint.TLabel")

    # ------------------------------------------------------------------ 写入
    def _on_insert(self) -> None:
        try:
            link = self.service.prepare(self._build_spec())
        except ValueError as exc:
            messagebox.showwarning("请检查输入", str(exc), parent=self.root)
            return

        mode = self._current_mode()
        if not self.service.connected:
            payload = link.formula if mode == "formula" else link.address
            kind = "HYPERLINK 公式" if mode == "formula" else "书签地址"
            self._copy_text(payload)
            self._log(f"离线模式：已复制{kind} → {payload}")
            messagebox.showinfo(
                "已复制到剪贴板",
                f"未连接到 WPS 表格，已将{kind}复制到剪贴板：\n\n{payload}\n\n"
                "请在 WPS 中右键单元格 → 超链接，粘贴到『地址』栏；"
                "或直接粘贴到单元格（公式模式下）。",
                parent=self.root,
            )
            return

        try:
            result = self.service.insert(link, mode)
        except (BridgeError, ServiceError) as exc:
            self._log(f"插入失败：{exc}")
            messagebox.showerror("插入失败", str(exc), parent=self.root)
            return

        method_name = _METHOD_NAMES.get(result.method, result.method)
        suffix = ""
        if mode == "auto" and result.method == "formula":
            suffix = "（超链接对象不可用，已自动回退公式）"
        self._log(
            f"已写入当前单元格（{method_name}）{suffix}："
            f"{result.address} ｜ 显示文本：{link.display_text}"
        )
        self._refresh_active_cell(force=True)

    def _on_catalog(self) -> None:
        book = self._current_book()
        if book is None or self._meta is None or not self._meta.sheets:
            messagebox.showwarning(
                "缺少目标", "请先选择包含至少一个工作表的目标工作簿。", parent=self.root
            )
            return
        if self.target_kind_var.get() != "cell":
            messagebox.showwarning(
                "请切换定位方式",
                "批量生成目录时，请在『定位到』中选择『单元格』。",
                parent=self.root,
            )
            return

        addr = self.service.active_cell_address() if self.service.connected else None
        if not self.service.connected:
            start_hint = "离线模式：不会直接写入，改为复制公式"
        elif addr:
            start_hint = f"当前选区左上角（当前单元格 {addr}）"
        else:
            start_hint = "当前选区左上角"

        dialog = CatalogDialog(
            self.root,
            sheet_names=[s.name for s in self._meta.sheets],
            default_cell=self.cell_var.get().strip() or "A1",
            start_hint=start_hint,
        )
        if dialog.result is None:
            return
        names, cell_ref = dialog.result

        try:
            links = self.service.prepare_catalog(book, names, cell_ref, self._current_options())
        except ValueError as exc:
            messagebox.showwarning("请检查输入", str(exc), parent=self.root)
            return
        mode = self._current_mode()

        if not self.service.connected:
            payload = "\n".join(link.formula for link in links)
            self._copy_text(payload)
            self._log(
                f"离线模式：已复制 {len(links)} 行目录公式到剪贴板（每行一个 HYPERLINK 公式）。"
            )
            messagebox.showinfo(
                "已复制到剪贴板",
                f"未连接到 WPS，已复制 {len(links)} 行 HYPERLINK 公式。\n"
                "在 WPS 中选中起始单元格后直接粘贴（Ctrl+V）即可生成目录。",
                parent=self.root,
            )
            return

        if not messagebox.askyesno(
            "确认写入",
            f"将从当前选区左上角向下覆盖写入 {len(links)} 行目录"
            "（显示文本为工作表名）。\n是否继续？",
            parent=self.root,
        ):
            return
        try:
            count, start_addr = self.service.write_catalog(links, mode)
        except (BridgeError, ServiceError) as exc:
            self._log(f"生成目录失败：{exc}")
            messagebox.showerror("生成目录失败", str(exc), parent=self.root)
            return
        self._log(f"已在当前工作表从 {start_addr} 起生成 {count} 行目录链接。")
        self._refresh_active_cell(force=True)

    def _on_match(self) -> None:
        if not self.service.connected:
            messagebox.showinfo("未连接 WPS", "该功能需要连接 WPS 表格。", parent=self.root)
            return
        if self.target_kind_var.get() != "cell":
            messagebox.showwarning(
                "请切换定位方式",
                "按选区文本匹配时，请在『定位到』中选择『单元格』（例如 A1）。",
                parent=self.root,
            )
            return
        book = self._current_book()
        if book is None or self._meta is None:
            messagebox.showwarning("缺少目标", "请先选择目标工作簿。", parent=self.root)
            return
        try:
            spec = self.service.prepare(self._build_spec()).spec
        except ValueError as exc:
            messagebox.showwarning("请检查输入", str(exc), parent=self.root)
            return

        try:
            links = self.service.prepare_catalog(
                book, [s.name for s in self._meta.sheets], spec.target, spec.options
            )
        except ValueError as exc:
            messagebox.showwarning("请检查输入", str(exc), parent=self.root)
            return

        mode = self._current_mode()
        try:
            matched, total = self.service.link_matching_cells(links, mode)
        except (BridgeError, ServiceError) as exc:
            self._log(f"匹配选区失败：{exc}")
            messagebox.showerror("匹配选区失败", str(exc), parent=self.root)
            return

        if matched == 0:
            self._log(f"匹配选区：共检查 {total} 个单元格，没有文本与目标工作簿的工作表名一致。")
            messagebox.showinfo(
                "未找到匹配",
                f"共检查 {total} 个单元格，没有文本与目标工作簿的工作表名一致。\n"
                "（匹配不区分大小写，并忽略首尾空格）",
                parent=self.root,
            )
        else:
            self._log(f"匹配选区：{matched}/{total} 个单元格已转换为超链接。")
            messagebox.showinfo(
                "已完成",
                f"已在 {total} 个单元格中匹配并写入 {matched} 个超链接。",
                parent=self.root,
            )
        self._refresh_active_cell(force=True)

    # ------------------------------------------------------------------ 剪贴板/日志/状态
    def _copy_text(self, text: str) -> None:
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self.root.update_idletasks()

    def _copy_address(self) -> None:
        value = self.addr_var.get()
        if not value:
            self._log("没有可复制的书签地址。")
            return
        self._copy_text(value)
        self._log(f"已复制书签地址：{value}")

    def _copy_formula(self) -> None:
        value = self.formula_var.get()
        if not value:
            self._log("没有可复制的 HYPERLINK 公式。")
            return
        self._copy_text(value)
        self._log(f"已复制 HYPERLINK 公式：{value}")

    def _on_focus_in(self, _event: Any = None) -> None:
        self._refresh_active_cell()

    def _refresh_active_cell(self, *, force: bool = False) -> None:
        now = time.monotonic()
        if not force and now - self._last_cell_poll < 0.4:
            return
        self._last_cell_poll = now
        if not self.service.connected:
            self.active_cell_label.configure(text="当前单元格：—（未连接）")
            return
        addr = self.service.active_cell_address()
        self.active_cell_label.configure(text=f"当前单元格：{addr}" if addr else "当前单元格：—")

    def _log(self, message: str) -> None:
        stamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"[{stamp}] {message}\n")
        try:
            lines = int(self.log_text.index("end-1c").split(".")[0])
            if lines > 300:
                self.log_text.delete("1.0", f"{lines - 300}.0")
        except Exception:
            pass
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _on_close(self) -> None:
        try:
            self.service.close()
        finally:
            self.root.destroy()


def main() -> None:
    """程序入口：创建 Tk 根窗口并进入事件循环。"""

    if sys.platform == "win32":
        try:
            from ctypes import windll  # type: ignore[attr-defined]

            # 开启高 DPI 感知，避免 Windows 缩放下界面模糊
            windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass

    root = tk.Tk()
    MainWindow(root)
    root.mainloop()


if __name__ == "__main__":
    main()
