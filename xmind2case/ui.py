"""Tkinter 桌面界面。"""

from __future__ import annotations

import logging
import queue
import threading
import tkinter as tk
import traceback
import unicodedata
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Sequence

from . import APP_NAME, __version__
from .execution import (
    SCOPE_LABELS,
    ExecutionError,
    load_execution_session,
)
from .execution_ui import ExecutionScopeDialog, ExecutionWindow
from .exporter import (
    EXTRA_HEADERS,
    default_header_name,
    export_to_excel,
    flatten_sheet,
)
from .models import (
    ConversionSummary,
    ParsedWorkbook,
    Topic,
    XMindConversionError,
)
from .parser import parse_xmind
from .runtime import (
    LOG_PATH,
    load_settings,
    open_local_path,
    resource_path,
    save_settings,
)

FONT_FAMILY = "Microsoft YaHei UI"

COLOR_BG = "#EDF2F8"
COLOR_CARD = "#FFFFFF"
COLOR_INK = "#1D2B3F"
COLOR_MUTED = "#69788C"
COLOR_FAINT = "#8E9BAD"
COLOR_BORDER = "#DCE4EF"
COLOR_PRIMARY = "#173B5E"
COLOR_PRIMARY_HOVER = "#22527B"
COLOR_PRIMARY_SOFT = "#EAF1FA"
COLOR_SOFT = "#F5F8FC"
COLOR_GREEN = "#267A62"
COLOR_GREEN_SOFT = "#E9F5F0"
COLOR_RED = "#B54747"
COLOR_BLUE = "#2C659B"
COLOR_DISABLED = "#8FA3B8"

PREVIEW_LIMIT = 300


class ScrollableHeaderEditor(tk.Frame):
    """高度自适应、内容可纵向滚动的表头编辑区域。"""

    def __init__(
        self,
        master: tk.Misc,
        bg: str = COLOR_SOFT,
        min_height: int = 50,
        max_height: int = 132,
    ) -> None:
        super().__init__(master, bg=bg)
        self.min_height = min_height
        self.max_height = max_height
        self.canvas = tk.Canvas(
            self,
            bg=bg,
            width=1,
            height=min_height,
            highlightthickness=0,
            bd=0,
        )
        self.scrollbar = ttk.Scrollbar(
            self,
            orient="vertical",
            command=self.canvas.yview,
            style="Editor.Vertical.TScrollbar",
        )
        self.canvas.configure(yscrollcommand=self._on_yscroll)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        self.scrollbar.grid(row=0, column=1, sticky="ns")
        self.scrollbar.grid_remove()
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self.inner = tk.Frame(self.canvas, bg=bg)
        self._window = self.canvas.create_window(
            (0, 0), window=self.inner, anchor="nw"
        )
        self.inner.bind("<Configure>", self._on_inner_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)
        self.canvas.bind("<MouseWheel>", self._on_mousewheel)
        self.inner.bind("<MouseWheel>", self._on_mousewheel)
        self._scrollbar_visible = False

    def clear(self) -> None:
        for child in self.inner.winfo_children():
            child.destroy()
        self.canvas.yview_moveto(0)

    def bind_wheel_tree(self, widget: tk.Misc) -> None:
        widget.bind("<MouseWheel>", self._on_mousewheel)
        for child in widget.winfo_children():
            self.bind_wheel_tree(child)

    def fit(self) -> None:
        self.update_idletasks()
        content_height = self.inner.winfo_reqheight()
        target = max(self.min_height, min(self.max_height, content_height))
        if int(self.canvas.cget("height")) != target:
            self.canvas.configure(height=target)
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        self._sync_scrollbar()

    def _on_inner_configure(self, _event: tk.Event) -> None:
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        self.after_idle(self.fit)

    def _on_canvas_configure(self, event: tk.Event) -> None:
        self.canvas.itemconfigure(self._window, width=event.width)
        self._sync_scrollbar()

    def _on_yscroll(self, first: str, last: str) -> None:
        self.scrollbar.set(first, last)
        try:
            needs = float(first) > 0.0 or float(last) < 1.0
        except ValueError:
            needs = False
        if needs and not self._scrollbar_visible:
            self.scrollbar.grid()
            self._scrollbar_visible = True
        elif not needs and self._scrollbar_visible:
            self.scrollbar.grid_remove()
            self._scrollbar_visible = False

    def _sync_scrollbar(self) -> None:
        needed = self.inner.winfo_reqheight() > int(self.canvas.cget("height")) + 1
        if needed and not self._scrollbar_visible:
            self.scrollbar.grid()
            self._scrollbar_visible = True
        elif not needed and self._scrollbar_visible:
            self.scrollbar.grid_remove()
            self._scrollbar_visible = False
            self.canvas.yview_moveto(0)

    def _on_mousewheel(self, event: tk.Event) -> str:
        if self.inner.winfo_reqheight() > int(self.canvas.cget("height")) + 1:
            delta = int(-event.delta / 120) if event.delta else 0
            self.canvas.yview_scroll(delta, "units")
        return "break"


class ConverterApp(tk.Tk):
    def __init__(self, initial_file: Path | None = None) -> None:
        super().__init__()
        self.logger = logging.getLogger("xmind2case")
        self._settings = load_settings()
        self._initial_headers: list[str] = list(self._settings.get("headers", []))
        self._last_input_dir = str(self._settings.get("last_input_dir", ""))
        self._last_output_dir = str(self._settings.get("last_output_dir", ""))
        stored_export = str(self._settings.get("last_export_path", "")).strip()
        self._last_generated_path: Path | None = (
            Path(stored_export)
            if stored_export and Path(stored_export).is_file()
            else None
        )

        self.parsed_workbook: ParsedWorkbook | None = None
        self._sheet_rows: list[list[tuple[Topic, ...]]] = []
        self._active_sheet_index = 0
        self._preview_depth = 0
        self._max_depth = 0
        self.header_vars: list[tk.StringVar] = []
        self._header_entries: list[tk.Entry] = []
        self._converting = False
        self._export_queue: queue.Queue[tuple[str, object]] | None = None
        self._brand_image: tk.PhotoImage | None = None
        self._execution_window: ExecutionWindow | None = None

        self._configure_window()
        self._configure_styles()
        self._build_banner()
        self._build_footer()
        self._build_body()
        self._bind_shortcuts()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        if initial_file is not None:
            self.after(120, lambda: self._load_input_path(str(initial_file)))

    # ------------------------------------------------------------------
    # 界面构建
    # ------------------------------------------------------------------

    def _configure_window(self) -> None:
        self.title(f"{APP_NAME} v{__version__}")
        self.configure(bg=COLOR_BG)
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        width = min(1240, max(1000, int(screen_width * 0.88)))
        height = min(830, max(700, int(screen_height * 0.88)))
        x = max(0, (screen_width - width) // 2)
        y = max(0, (screen_height - height) // 2 - 12)
        self.geometry(f"{width}x{height}+{x}+{y}")
        self.minsize(1000, 700)

        try:
            self.iconbitmap(str(resource_path("assets/app.ico")))
        except (tk.TclError, OSError):
            try:
                image = tk.PhotoImage(file=str(resource_path("assets/app_ui.png")))
                self.iconphoto(True, image)
                self._brand_image = image
            except (tk.TclError, OSError):
                self._brand_image = None

    def _configure_styles(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure(
            ".",
            font=(FONT_FAMILY, 10),
            background=COLOR_BG,
            foreground=COLOR_INK,
        )
        style.configure(
            "Preview.Treeview",
            background=COLOR_CARD,
            fieldbackground=COLOR_CARD,
            foreground=COLOR_INK,
            rowheight=30,
            font=(FONT_FAMILY, 10),
            borderwidth=0,
            relief="flat",
        )
        style.configure(
            "Preview.Treeview.Heading",
            background="#F1F5FA",
            foreground="#516176",
            font=(FONT_FAMILY, 9, "bold"),
            relief="flat",
            borderwidth=0,
            padding=(8, 8),
        )
        style.map(
            "Preview.Treeview",
            background=[("selected", "#DDEBFA")],
            foreground=[("selected", COLOR_INK)],
        )
        style.map(
            "Preview.Treeview.Heading",
            background=[("active", "#EAF0F7")],
        )
        style.configure(
            "TCombobox",
            fieldbackground=COLOR_CARD,
            background=COLOR_CARD,
            foreground=COLOR_INK,
            bordercolor=COLOR_BORDER,
            arrowcolor=COLOR_PRIMARY,
            lightcolor=COLOR_BORDER,
            darkcolor=COLOR_BORDER,
            padding=(8, 4),
        )
        style.map(
            "TCombobox",
            fieldbackground=[("readonly", COLOR_CARD)],
            foreground=[("readonly", COLOR_INK)],
            selectbackground=[("readonly", COLOR_CARD)],
            selectforeground=[("readonly", COLOR_INK)],
        )
        style.configure(
            "TCheckbutton",
            background=COLOR_CARD,
            foreground=COLOR_MUTED,
            font=(FONT_FAMILY, 9),
            padding=0,
        )
        style.map(
            "TCheckbutton",
            background=[("active", COLOR_CARD)],
            foreground=[("active", COLOR_INK)],
        )
        style.configure(
            "Editor.Vertical.TScrollbar",
            background="#D5DFEC",
            troughcolor=COLOR_SOFT,
            bordercolor=COLOR_SOFT,
            arrowcolor="#7D8CA1",
            width=10,
        )
        style.configure(
            "Tree.Vertical.TScrollbar",
            background="#D5DFEC",
            troughcolor=COLOR_CARD,
            bordercolor=COLOR_CARD,
            arrowcolor="#7D8CA1",
            width=12,
        )
        style.configure(
            "Tree.Horizontal.TScrollbar",
            background="#D5DFEC",
            troughcolor=COLOR_CARD,
            bordercolor=COLOR_CARD,
            arrowcolor="#7D8CA1",
        )
        style.configure(
            "Accent.Horizontal.TProgressbar",
            troughcolor="#E6EDF6",
            background=COLOR_GREEN,
            bordercolor=COLOR_CARD,
            lightcolor=COLOR_GREEN,
            darkcolor=COLOR_GREEN,
            thickness=5,
        )
        self.option_add("*TCombobox*Listbox.font", (FONT_FAMILY, 10))
        self.option_add("*TCombobox*Listbox.background", COLOR_CARD)
        self.option_add("*TCombobox*Listbox.foreground", COLOR_INK)

    def _build_banner(self) -> None:
        banner = tk.Frame(self, bg=COLOR_PRIMARY, height=78)
        banner.pack(fill="x", side="top")
        banner.pack_propagate(False)

        left = tk.Frame(banner, bg=COLOR_PRIMARY)
        left.pack(side="left", fill="both", padx=(24, 0), pady=11)

        logo = self._create_logo(left)
        logo.pack(side="left", padx=(0, 14))

        text_area = tk.Frame(left, bg=COLOR_PRIMARY)
        text_area.pack(side="left", fill="both", expand=True)
        tk.Label(
            text_area,
            text=APP_NAME,
            bg=COLOR_PRIMARY,
            fg="#FFFFFF",
            font=(FONT_FAMILY, 17, "bold"),
            anchor="w",
        ).pack(anchor="w")
        tk.Label(
            text_area,
            text="把 XMind 层级变成测试用例，并在 Excel 中逐条执行标注",
            bg=COLOR_PRIMARY,
            fg="#BFD1E6",
            font=(FONT_FAMILY, 9),
            anchor="w",
        ).pack(anchor="w", pady=(3, 0))

        right = tk.Frame(banner, bg=COLOR_PRIMARY)
        right.pack(side="right", padx=(10, 26), pady=14)
        badge = tk.Label(
            right,
            text="本地处理  ·  文件不上传",
            bg="#244C70",
            fg="#D8E7F6",
            font=(FONT_FAMILY, 8),
            padx=10,
            pady=4,
        )
        badge.pack(anchor="e")
        tk.Label(
            right,
            text=f"v{__version__}",
            bg=COLOR_PRIMARY,
            fg="#8FADCB",
            font=(FONT_FAMILY, 8),
        ).pack(anchor="e", pady=(5, 0))

        accent = tk.Frame(self, bg=COLOR_GREEN, height=3)
        accent.pack(fill="x", side="top")

    def _create_logo(self, parent: tk.Misc) -> tk.Widget:
        image_path = resource_path("assets/app_ui.png")
        if image_path.exists():
            try:
                image = tk.PhotoImage(file=str(image_path))
                if image.width() > 92:
                    factor = max(1, round(image.width() / 48))
                    image = image.subsample(factor, factor)
                self._brand_image = image
                return tk.Label(parent, image=image, bg=COLOR_PRIMARY, bd=0)
            except tk.TclError:
                pass

        canvas = tk.Canvas(
            parent,
            width=48,
            height=48,
            bg=COLOR_PRIMARY,
            highlightthickness=0,
            bd=0,
        )
        canvas.create_oval(2, 2, 46, 46, fill="#FFFFFF", outline="")
        canvas.create_line(16, 24, 27, 24, fill=COLOR_PRIMARY, width=2)
        canvas.create_line(27, 24, 34, 16, fill=COLOR_PRIMARY, width=2)
        canvas.create_line(27, 24, 34, 32, fill=COLOR_PRIMARY, width=2)
        for x, y in ((13, 24), (34, 16), (34, 32)):
            canvas.create_oval(x - 3, y - 3, x + 3, y + 3, fill=COLOR_PRIMARY, outline="")
        return canvas

    def _build_footer(self) -> None:
        footer = tk.Frame(self, bg=COLOR_BG)
        footer.pack(fill="x", side="bottom", padx=24, pady=(4, 6))

        self._status_dot = tk.Canvas(
            footer,
            width=10,
            height=10,
            bg=COLOR_BG,
            highlightthickness=0,
            bd=0,
        )
        self._status_dot.pack(side="left", padx=(0, 7))
        self._status_dot_id = self._status_dot.create_oval(
            2, 2, 8, 8, fill=COLOR_GREEN, outline=""
        )
        self.status_var = tk.StringVar(value="就绪 · 选择 XMind 文件开始")
        self._status_label = tk.Label(
            footer,
            textvariable=self.status_var,
            bg=COLOR_BG,
            fg=COLOR_MUTED,
            font=(FONT_FAMILY, 8),
            anchor="w",
        )
        self._status_label.pack(side="left", fill="x", expand=True)
        tk.Label(
            footer,
            text=f"v{__version__} · 所有转换均在本机完成",
            bg=COLOR_BG,
            fg=COLOR_FAINT,
            font=(FONT_FAMILY, 8),
        ).pack(side="right")

    def _build_body(self) -> None:
        body = tk.Frame(self, bg=COLOR_BG)
        body.pack(fill="both", expand=True, padx=22, pady=(12, 0))
        body.grid_rowconfigure(0, weight=1)
        body.grid_columnconfigure(0, weight=0, minsize=420)
        body.grid_columnconfigure(1, weight=1)

        self._build_config_card(body)
        self._build_preview_card(body)

    def _build_config_card(self, parent: tk.Misc) -> None:
        card = tk.Frame(
            parent,
            bg=COLOR_CARD,
            highlightbackground=COLOR_BORDER,
            highlightthickness=1,
            bd=0,
        )
        card.grid(row=0, column=0, sticky="nsew", padx=(0, 14))
        inner = tk.Frame(card, bg=COLOR_CARD)
        inner.pack(fill="both", expand=True, padx=20, pady=15)

        # 固定在底部的操作区
        action_area = tk.Frame(inner, bg=COLOR_CARD)
        action_area.pack(side="bottom", fill="x", pady=(9, 0))
        button_row = tk.Frame(action_area, bg=COLOR_CARD)
        button_row.pack(fill="x")
        self.convert_button = tk.Button(
            button_row,
            text="开始转换  →",
            command=self._start_export,
            bg="#C8D4E1",
            fg="#FFFFFF",
            activebackground=COLOR_PRIMARY_HOVER,
            activeforeground="#FFFFFF",
            disabledforeground="#F4F7FB",
            font=(FONT_FAMILY, 10, "bold"),
            relief="flat",
            bd=0,
            padx=8,
            pady=8,
            cursor="arrow",
            state="disabled",
        )
        self.convert_button.pack(side="left", fill="x", expand=True)
        self.execute_button = tk.Button(
            button_row,
            text="开始执行  ▶",
            command=self._start_execution,
            bg="#E5F3EC",
            fg="#236A54",
            activebackground="#D7EBE1",
            activeforeground="#174D3D",
            disabledforeground="#9EADA6",
            font=(FONT_FAMILY, 10, "bold"),
            relief="flat",
            bd=0,
            padx=8,
            pady=8,
            cursor="hand2",
        )
        self.execute_button.pack(side="left", fill="x", expand=True, padx=(8, 0))
        self.progress = ttk.Progressbar(
            action_area,
            mode="indeterminate",
            style="Accent.Horizontal.TProgressbar",
            length=280,
        )

        content = tk.Frame(inner, bg=COLOR_CARD)
        content.pack(side="top", fill="both", expand=True)

        # 1. 文件
        self._section_title(content, 1, "选择文件")
        self.file_picker = self._build_file_picker(content)
        self.file_picker.pack(fill="x", pady=(8, 0))

        self._divider(content)

        # 2. 表头
        heading_row = self._section_title(content, 2, "自定义表头")
        self.reset_headers_button = tk.Button(
            heading_row,
            text="恢复默认",
            command=self._reset_headers,
            bg=COLOR_CARD,
            fg=COLOR_BLUE,
            activebackground=COLOR_CARD,
            activeforeground=COLOR_PRIMARY,
            font=(FONT_FAMILY, 8),
            relief="flat",
            bd=0,
            padx=0,
            pady=0,
            cursor="hand2",
            state="disabled",
        )
        self.reset_headers_button.pack(side="right")
        tk.Label(
            content,
            text="每一级对应 Excel 的一列，名称可自由修改",
            bg=COLOR_CARD,
            fg=COLOR_MUTED,
            font=(FONT_FAMILY, 8),
            anchor="w",
        ).pack(fill="x", pady=(3, 0))

        editor_border = tk.Frame(
            content,
            bg=COLOR_BORDER,
            highlightthickness=0,
            bd=0,
        )
        editor_border.pack(fill="x", pady=(8, 0))
        self.header_editor = ScrollableHeaderEditor(editor_border)
        self.header_editor.pack(fill="x", padx=1, pady=1)
        self._show_header_placeholder()

        self._divider(content)

        # 3. 导出
        self._section_title(content, 3, "导出设置")
        output_row = tk.Frame(content, bg=COLOR_CARD)
        output_row.pack(fill="x", pady=(8, 0))
        output_border = tk.Frame(
            output_row,
            bg="#F7F9FC",
            highlightbackground=COLOR_BORDER,
            highlightthickness=1,
            bd=0,
        )
        output_border.pack(side="left", fill="x", expand=True)
        self.output_var = tk.StringVar(value="")
        self.output_entry = tk.Entry(
            output_border,
            textvariable=self.output_var,
            bg="#F7F9FC",
            fg=COLOR_INK,
            insertbackground=COLOR_PRIMARY,
            relief="flat",
            bd=0,
            font=(FONT_FAMILY, 9),
            disabledbackground="#F7F9FC",
            disabledforeground=COLOR_FAINT,
            state="disabled",
        )
        self.output_entry.pack(fill="x", padx=9, pady=8)
        self.browse_output_button = tk.Button(
            output_row,
            text="浏览",
            command=self._choose_output,
            bg="#EEF3F9",
            fg=COLOR_BLUE,
            activebackground="#E2EBF5",
            activeforeground=COLOR_PRIMARY,
            font=(FONT_FAMILY, 9),
            relief="flat",
            bd=0,
            padx=12,
            pady=7,
            cursor="hand2",
            state="disabled",
        )
        self.browse_output_button.pack(side="left", padx=(7, 0))

        self.open_after_var = tk.BooleanVar(
            value=bool(self._settings.get("open_after_export", True))
        )
        open_check = ttk.Checkbutton(
            content,
            text="转换完成后自动打开 Excel",
            variable=self.open_after_var,
            style="TCheckbutton",
            cursor="hand2",
        )
        open_check.pack(anchor="w", pady=(6, 0))

    def _build_file_picker(self, parent: tk.Misc) -> tk.Frame:
        picker = tk.Frame(
            parent,
            bg="#F4F8FD",
            highlightbackground="#D8E4F2",
            highlightthickness=1,
            bd=0,
            cursor="hand2",
        )
        icon = tk.Label(
            picker,
            text="X",
            bg=COLOR_PRIMARY,
            fg="#FFFFFF",
            font=(FONT_FAMILY, 13, "bold"),
            width=2,
            height=1,
        )
        icon.pack(side="left", padx=(11, 9), pady=9)

        texts = tk.Frame(picker, bg="#F4F8FD")
        texts.pack(side="left", fill="both", expand=True, pady=8)
        self.file_title_var = tk.StringVar(value="点击选择 XMind 文件")
        self.file_subtitle_var = tk.StringVar(
            value="支持 XMind 8 / XMind 2020 及以上"
        )
        self.file_title_label = tk.Label(
            texts,
            textvariable=self.file_title_var,
            bg="#F4F8FD",
            fg=COLOR_INK,
            font=(FONT_FAMILY, 10, "bold"),
            anchor="w",
            justify="left",
            wraplength=250,
        )
        self.file_title_label.pack(fill="x", anchor="w")
        self.file_subtitle_label = tk.Label(
            texts,
            textvariable=self.file_subtitle_var,
            bg="#F4F8FD",
            fg=COLOR_MUTED,
            font=(FONT_FAMILY, 8),
            anchor="w",
            justify="left",
            wraplength=250,
        )
        self.file_subtitle_label.pack(fill="x", anchor="w", pady=(3, 0))

        arrow = tk.Label(
            picker,
            text="›",
            bg="#F4F8FD",
            fg="#7F95AE",
            font=(FONT_FAMILY, 18),
        )
        arrow.pack(side="right", padx=(4, 12))

        for widget in (picker, icon, texts, self.file_title_label, self.file_subtitle_label, arrow):
            widget.bind("<Button-1>", self._on_file_picker_click)
        return picker

    def _section_title(self, parent: tk.Misc, number: int, text: str) -> tk.Frame:
        row = tk.Frame(parent, bg=COLOR_CARD)
        row.pack(fill="x")
        badge = tk.Label(
            row,
            text=str(number),
            bg=COLOR_PRIMARY_SOFT,
            fg=COLOR_PRIMARY,
            font=(FONT_FAMILY, 8, "bold"),
            width=2,
            pady=2,
        )
        badge.pack(side="left")
        tk.Label(
            row,
            text=text,
            bg=COLOR_CARD,
            fg=COLOR_INK,
            font=(FONT_FAMILY, 10, "bold"),
            anchor="w",
        ).pack(side="left", padx=(8, 0))
        return row

    def _divider(self, parent: tk.Misc) -> None:
        tk.Frame(parent, bg=COLOR_BORDER, height=1).pack(
            fill="x", pady=(10, 10)
        )

    def _build_preview_card(self, parent: tk.Misc) -> None:
        card = tk.Frame(
            parent,
            bg=COLOR_CARD,
            highlightbackground=COLOR_BORDER,
            highlightthickness=1,
            bd=0,
        )
        card.grid(row=0, column=1, sticky="nsew")
        inner = tk.Frame(card, bg=COLOR_CARD)
        inner.pack(fill="both", expand=True, padx=20, pady=18)
        inner.grid_columnconfigure(0, weight=1)
        inner.grid_rowconfigure(2, weight=1)

        head = tk.Frame(inner, bg=COLOR_CARD)
        head.grid(row=0, column=0, sticky="ew")
        tk.Label(
            head,
            text="用例预览",
            bg=COLOR_CARD,
            fg=COLOR_INK,
            font=(FONT_FAMILY, 12, "bold"),
        ).pack(side="left")
        self.preview_count_label = tk.Label(
            head,
            text="等待选择文件",
            bg=COLOR_PRIMARY_SOFT,
            fg=COLOR_PRIMARY,
            font=(FONT_FAMILY, 8, "bold"),
            padx=9,
            pady=2,
        )
        self.preview_count_label.pack(side="left", padx=(9, 0))

        self.sheet_selector_frame = tk.Frame(head, bg=COLOR_CARD)
        tk.Label(
            self.sheet_selector_frame,
            text="画布",
            bg=COLOR_CARD,
            fg=COLOR_MUTED,
            font=(FONT_FAMILY, 8),
        ).pack(side="left", padx=(0, 6))
        self.sheet_combo = ttk.Combobox(
            self.sheet_selector_frame,
            state="readonly",
            width=18,
            font=(FONT_FAMILY, 9),
        )
        self.sheet_combo.pack(side="left")
        self.sheet_combo.bind("<<ComboboxSelected>>", self._on_sheet_selected)

        self.preview_meta_var = tk.StringVar(
            value="选择 XMind 文件后，这里会显示从根到叶子的每一行"
        )
        tk.Label(
            inner,
            textvariable=self.preview_meta_var,
            bg=COLOR_CARD,
            fg=COLOR_MUTED,
            font=(FONT_FAMILY, 8),
            anchor="w",
        ).grid(row=1, column=0, sticky="ew", pady=(5, 0))

        tree_container = tk.Frame(
            inner,
            bg="#F7F9FC",
            highlightbackground=COLOR_BORDER,
            highlightthickness=1,
            bd=0,
        )
        tree_container.grid(row=2, column=0, sticky="nsew", pady=(12, 0))
        tree_container.grid_rowconfigure(0, weight=1)
        tree_container.grid_columnconfigure(0, weight=1)

        self.preview_tree = ttk.Treeview(
            tree_container,
            show="headings",
            style="Preview.Treeview",
            selectmode="browse",
        )
        self.preview_tree.grid(row=0, column=0, sticky="nsew")
        self.tree_vscroll = ttk.Scrollbar(
            tree_container,
            orient="vertical",
            command=self.preview_tree.yview,
            style="Tree.Vertical.TScrollbar",
        )
        self.tree_vscroll.grid(row=0, column=1, sticky="ns")
        self.tree_vscroll.grid_remove()
        self.tree_hscroll = ttk.Scrollbar(
            tree_container,
            orient="horizontal",
            command=self.preview_tree.xview,
            style="Tree.Horizontal.TScrollbar",
        )
        self.tree_hscroll.grid(row=1, column=0, sticky="ew")
        self.tree_hscroll.grid_remove()
        self.preview_tree.configure(
            yscrollcommand=self.tree_vscroll.set,
            xscrollcommand=self.tree_hscroll.set,
        )
        self.preview_tree.tag_configure("odd", background="#F8FAFD")
        self.preview_tree.tag_configure("even", background="#FFFFFF")

        self._build_preview_placeholder(tree_container)

        footer = tk.Frame(inner, bg=COLOR_CARD)
        footer.grid(row=3, column=0, sticky="ew", pady=(9, 0))
        tk.Label(
            footer,
            text="同一上级自动合并 · 末两列带下拉选项，默认留空",
            bg=COLOR_CARD,
            fg=COLOR_FAINT,
            font=(FONT_FAMILY, 8),
            anchor="w",
        ).pack(side="left")
        self.preview_limit_label = tk.Label(
            footer,
            text="",
            bg=COLOR_CARD,
            fg=COLOR_FAINT,
            font=(FONT_FAMILY, 8),
        )
        self.preview_limit_label.pack(side="right")

    def _build_preview_placeholder(self, parent: tk.Misc) -> None:
        self.preview_placeholder = tk.Frame(parent, bg=COLOR_CARD)
        self.preview_placeholder.place(relx=0.5, rely=0.46, anchor="center")

        icon = tk.Canvas(
            self.preview_placeholder,
            width=58,
            height=58,
            bg=COLOR_CARD,
            highlightthickness=0,
            bd=0,
        )
        icon.pack()
        icon.create_oval(2, 2, 56, 56, fill="#EAF1F9", outline="")
        icon.create_text(
            29,
            28,
            text="X",
            fill=COLOR_PRIMARY,
            font=(FONT_FAMILY, 18, "bold"),
        )
        tk.Label(
            self.preview_placeholder,
            text="选择 XMind 文件后预览测试用例",
            bg=COLOR_CARD,
            fg=COLOR_INK,
            font=(FONT_FAMILY, 10, "bold"),
        ).pack(pady=(10, 0))
        tk.Label(
            self.preview_placeholder,
            text="每条从根到叶子的路径 = 一行用例",
            bg=COLOR_CARD,
            fg=COLOR_MUTED,
            font=(FONT_FAMILY, 8),
        ).pack(pady=(4, 0))

    # ------------------------------------------------------------------
    # 交互
    # ------------------------------------------------------------------

    def _bind_shortcuts(self) -> None:
        self.bind("<Control-o>", lambda _event: self._choose_input())
        self.bind("<Control-O>", lambda _event: self._choose_input())
        self.bind("<Control-Return>", self._on_ctrl_enter)
        self.bind("<Control-KP_Enter>", self._on_ctrl_enter)

    def _on_ctrl_enter(self, _event: tk.Event) -> str:
        if str(self.convert_button["state"]) == tk.NORMAL:
            self._start_export()
        return "break"

    def _on_file_picker_click(self, _event: tk.Event) -> None:
        self._choose_input()

    def _choose_input(self) -> None:
        if self._converting:
            return
        initial_dir = self._last_input_dir
        if not Path(initial_dir).is_dir():
            initial_dir = str(Path.home())
        path = filedialog.askopenfilename(
            parent=self,
            title="选择 XMind 文件",
            initialdir=initial_dir,
            filetypes=[("XMind 文件", "*.xmind"), ("所有文件", "*.*")],
        )
        if path:
            self._load_input_path(path)

    def load_input_file(self, path: str | Path) -> None:
        """供启动参数调用：载入一个 XMind 文件。"""

        self._load_input_path(str(path))

    def _load_input_path(self, path: str) -> None:
        if self._converting:
            return
        if not Path(path).is_file():
            messagebox.showerror(
                "无法读取文件",
                f"找不到文件：\n{path}",
                parent=self,
            )
            return
        self._set_status("正在读取 XMind 文件…", "working")
        self.update_idletasks()
        try:
            parsed = parse_xmind(path)
            sheet_rows = [flatten_sheet(sheet) for sheet in parsed.sheets]
            if not any(sheet_rows):
                raise XMindConversionError("没有找到可以导出的叶子节点。")
        except Exception as exc:
            self.logger.exception("读取 XMind 失败：%s", path)
            message = (
                str(exc)
                if isinstance(exc, XMindConversionError)
                else f"读取文件时发生未预期的错误：{exc}"
            )
            self._set_status("读取失败", "error")
            messagebox.showerror("无法读取文件", message, parent=self)
            return

        self.parsed_workbook = parsed
        self._sheet_rows = sheet_rows
        self._max_depth = 0
        for rows in sheet_rows:
            for row in rows:
                if len(row) > self._max_depth:
                    self._max_depth = len(row)

        self._last_input_dir = str(Path(path).parent)
        self._ensure_header_vars(self._max_depth)
        self._render_header_editor(self._max_depth)
        self._prepare_sheet_choices()
        self._load_sheet_preview(0)

        filename = Path(path).name
        self.file_title_var.set(_truncate_visual(filename, 34))
        total_cases = sum(len(rows) for rows in sheet_rows)
        self.file_subtitle_var.set(
            f"{len(parsed.sheets)} 个画布 · {total_cases:,} 条用例 · 点击更换"
        )

        default_output = Path(path).with_name(
            f"{Path(path).stem}_测试用例.xlsx"
        )
        self.output_entry.configure(state="normal")
        self._set_output_path(default_output)
        self.browse_output_button.configure(
            state="normal", cursor="hand2", fg=COLOR_BLUE
        )
        self.reset_headers_button.configure(state="normal", cursor="hand2", fg=COLOR_BLUE)
        self.convert_button.configure(
            state="normal",
            bg=COLOR_PRIMARY,
            fg="#FFFFFF",
            cursor="hand2",
            text="开始转换  →",
        )
        self.preview_placeholder.place_forget()
        self._set_status(
            f"已读取 {len(parsed.sheets)} 个画布，共 {total_cases:,} 条用例",
            "success",
        )
        self._save_preferences()

    def _choose_output(self) -> None:
        if self.parsed_workbook is None:
            return
        initial_dir = self._last_output_dir
        if not Path(initial_dir).is_dir():
            initial_dir = str(Path(self.output_var.get()).parent)
        initial_file = Path(self.output_var.get()).name or "测试用例.xlsx"
        path = filedialog.asksaveasfilename(
            parent=self,
            title="选择 Excel 输出位置",
            initialdir=initial_dir,
            initialfile=initial_file,
            defaultextension=".xlsx",
            filetypes=[("Excel 工作簿", "*.xlsx")],
        )
        if path:
            output = Path(path)
            if output.suffix.lower() != ".xlsx":
                output = output.with_suffix(".xlsx")
            self._set_output_path(output)
            self._last_output_dir = str(output.parent)

    def _set_output_path(self, path: str | Path) -> None:
        self.output_var.set(str(path))
        self.after_idle(lambda: self.output_entry.xview_moveto(1.0))

    def _ensure_header_vars(self, depth: int) -> None:
        if not self.header_vars:
            initial_count = max(depth, len(self._initial_headers))
            for index in range(initial_count):
                stored = (
                    self._initial_headers[index]
                    if index < len(self._initial_headers)
                    else default_header_name(index)
                )
                self._add_header_var(stored)
        while len(self.header_vars) < depth:
            self._add_header_var(default_header_name(len(self.header_vars)))

    def _add_header_var(self, value: str) -> None:
        var = tk.StringVar(value=value)
        var.trace_add("write", self._on_header_edited)
        self.header_vars.append(var)

    def _render_header_editor(self, depth: int) -> None:
        editor = self.header_editor
        editor.clear()
        self._header_entries = []
        for index in range(depth):
            row = tk.Frame(editor.inner, bg=COLOR_SOFT)
            row.pack(fill="x", padx=8, pady=2)
            level = tk.Label(
                row,
                text=f"第 {index + 1} 层",
                bg=COLOR_SOFT,
                fg=COLOR_MUTED,
                font=(FONT_FAMILY, 8),
                width=6,
                anchor="w",
            )
            level.pack(side="left")
            entry = tk.Entry(
                row,
                textvariable=self.header_vars[index],
                bg="#FFFFFF",
                fg=COLOR_INK,
                insertbackground=COLOR_PRIMARY,
                relief="flat",
                bd=0,
                highlightthickness=1,
                highlightbackground=COLOR_BORDER,
                highlightcolor=COLOR_PRIMARY,
                font=(FONT_FAMILY, 9),
            )
            entry.pack(side="left", fill="x", expand=True, ipady=4)
            self._header_entries.append(entry)
            editor.bind_wheel_tree(row)
        editor.after_idle(editor.fit)

    def _show_header_placeholder(self) -> None:
        self.header_editor.clear()
        label = tk.Label(
            self.header_editor.inner,
            text="选择文件后，将自动生成各层级表头",
            bg=COLOR_SOFT,
            fg=COLOR_FAINT,
            font=(FONT_FAMILY, 8),
            anchor="center",
        )
        label.pack(fill="x", padx=10, pady=18)
        self.header_editor.bind_wheel_tree(label)
        self.header_editor.after_idle(self.header_editor.fit)

    def _on_header_edited(self, *_args: object) -> None:
        self._refresh_preview_headings()

    def _reset_headers(self) -> None:
        if self.parsed_workbook is None:
            return
        for index in range(self._max_depth):
            if index < len(self.header_vars):
                self.header_vars[index].set(default_header_name(index))
        self._set_status("已恢复默认表头", "success")

    def _header_text(self, index: int) -> str:
        if index < len(self.header_vars):
            value = self.header_vars[index].get().strip()
            if value:
                return value
        return default_header_name(index)

    def _collect_headers(self, depth: int) -> list[str]:
        return [self._header_text(index) for index in range(depth)]

    def _refresh_preview_headings(self) -> None:
        if not self._preview_depth:
            return
        for index in range(self._preview_depth):
            column_id = f"data_{index}"
            self.preview_tree.heading(column_id, text=self._header_text(index))

    def _prepare_sheet_choices(self) -> None:
        assert self.parsed_workbook is not None
        labels: list[str] = []
        seen: dict[str, int] = {}
        for sheet in self.parsed_workbook.sheets:
            count = seen.get(sheet.name, 0) + 1
            seen[sheet.name] = count
            label = sheet.name if count == 1 else f"{sheet.name} ({count})"
            labels.append(_middle_ellipsis(label, 26))
        self.sheet_combo["values"] = labels
        self.sheet_combo.current(0)
        if len(labels) > 1:
            self.sheet_selector_frame.pack(side="right")
        else:
            self.sheet_selector_frame.pack_forget()

    def _on_sheet_selected(self, _event: tk.Event | None = None) -> None:
        index = self.sheet_combo.current()
        if index >= 0:
            self._load_sheet_preview(index)

    def _load_sheet_preview(self, index: int) -> None:
        assert self.parsed_workbook is not None
        if index < 0 or index >= len(self._sheet_rows):
            return
        self._active_sheet_index = index
        if self.sheet_combo.current() != index:
            self.sheet_combo.current(index)
        sheet = self.parsed_workbook.sheets[index]
        rows = self._sheet_rows[index]
        depth = max((len(row) for row in rows), default=0)
        if depth == 0:
            return
        self._preview_depth = depth
        self._populate_preview(rows, depth)
        self.tree_vscroll.grid()
        self.tree_hscroll.grid()
        self.preview_count_label.configure(
            text=f"{len(rows):,} 条用例",
            bg=COLOR_GREEN_SOFT,
            fg=COLOR_GREEN,
        )
        sheet_label = _middle_ellipsis(sheet.name, 28)
        self.preview_meta_var.set(
            f"画布「{sheet_label}」 · {depth} 个层级 + {len(EXTRA_HEADERS)} 个字段"
            f" · 完整导出 {len(rows):,} 行"
        )
        self.preview_limit_label.configure(
            text=f"最多预览 {PREVIEW_LIMIT} 行" if len(rows) > PREVIEW_LIMIT else ""
        )
        self.preview_placeholder.place_forget()

    def _populate_preview(self, rows: Sequence[tuple[Topic, ...]], depth: int) -> None:
        columns = (
            ["__index__"]
            + [f"data_{index}" for index in range(depth)]
            + [f"extra_{index}" for index in range(len(EXTRA_HEADERS))]
        )
        self.preview_tree.configure(columns=columns)
        self.preview_tree.heading("__index__", text="序号", anchor="center")
        self.preview_tree.column(
            "__index__", width=52, minwidth=46, stretch=False, anchor="center"
        )
        for index in range(depth):
            column_id = f"data_{index}"
            width = self._preview_column_width(rows, index, self._header_text(index))
            self.preview_tree.heading(
                column_id,
                text=self._header_text(index),
                anchor="center",
            )
            self.preview_tree.column(
                column_id,
                width=width,
                minwidth=78,
                stretch=True,
                anchor="center",
            )
        for index, header in enumerate(EXTRA_HEADERS):
            column_id = f"extra_{index}"
            width = max(90, min(150, _display_width(header) * 8 + 26))
            self.preview_tree.heading(column_id, text=header, anchor="center")
            self.preview_tree.column(
                column_id,
                width=width,
                minwidth=90,
                stretch=True,
                anchor="center",
            )

        self.preview_tree.delete(*self.preview_tree.get_children())
        for offset, path in enumerate(rows[:PREVIEW_LIMIT]):
            values = [str(offset + 1)]
            for index in range(depth):
                values.append(path[index].title if index < len(path) else "")
            values.extend(["" for _ in EXTRA_HEADERS])
            self.preview_tree.insert(
                "",
                "end",
                values=values,
                tags=("odd" if offset % 2 else "even",),
            )
        if rows:
            first = self.preview_tree.get_children()
            if first:
                self.preview_tree.see(first[0])

    def _preview_column_width(
        self,
        rows: Sequence[tuple[Topic, ...]],
        column_index: int,
        header: str,
    ) -> int:
        widest = _display_width(header)
        for path in rows[:PREVIEW_LIMIT]:
            if column_index < len(path):
                widest = max(widest, _display_width(path[column_index].title))
        return max(90, min(230, widest * 8 + 26))

    # ------------------------------------------------------------------
    # 导出
    # ------------------------------------------------------------------

    def _start_export(self) -> None:
        if self._converting or self.parsed_workbook is None:
            return
        output_text = self.output_var.get().strip().strip('"')
        if not output_text:
            self._choose_output()
            output_text = self.output_var.get().strip()
            if not output_text:
                return

        output = Path(output_text)
        if output.suffix.lower() != ".xlsx":
            output = output.with_suffix(".xlsx")
            self._set_output_path(output)
        if output.exists() and output.is_dir():
            messagebox.showerror(
                "输出路径无效",
                "输出路径是一个文件夹，请指定具体的 .xlsx 文件名。",
                parent=self,
            )
            return
        if output.exists():
            if not messagebox.askyesno(
                "覆盖已有文件",
                f"文件已存在：\n{output}\n\n是否覆盖？",
                parent=self,
            ):
                return

        headers = self._collect_headers(self._max_depth)
        parsed = self.parsed_workbook
        self._last_output_dir = str(output.parent)
        self._converting = True
        self.convert_button.configure(
            state="disabled",
            cursor="arrow",
            text="正在生成 Excel…",
            bg=COLOR_DISABLED,
        )
        self.execute_button.configure(state="disabled", cursor="arrow")
        self.progress.pack(fill="x", pady=(9, 0))
        self.progress.start(12)
        self._set_status("正在生成 Excel 测试用例…", "working")

        result_queue: queue.Queue[tuple[str, object]] = queue.Queue()
        self._export_queue = result_queue

        def worker() -> None:
            try:
                summary = export_to_excel(parsed, headers, output)
                result_queue.put(("success", summary))
            except Exception as exc:  # 线程中的异常交给主线程展示
                self.logger.exception("导出 Excel 失败")
                result_queue.put(("error", exc))

        threading.Thread(target=worker, daemon=True, name="xmind-export").start()
        self.after(100, self._poll_export_result)

    def _poll_export_result(self) -> None:
        if self._export_queue is None:
            return
        try:
            status, payload = self._export_queue.get_nowait()
        except queue.Empty:
            self.after(100, self._poll_export_result)
            return

        self._export_queue = None
        self._converting = False
        self.progress.stop()
        self.progress.pack_forget()
        self.convert_button.configure(
            state="normal",
            cursor="hand2",
            text="开始转换  →",
            bg=COLOR_PRIMARY,
            fg="#FFFFFF",
        )
        self.execute_button.configure(state="normal", cursor="hand2")

        if status == "error":
            exc = payload
            assert isinstance(exc, Exception)
            self._set_status("转换失败", "error")
            if isinstance(exc, XMindConversionError):
                message = str(exc)
            else:
                message = (
                    f"发生未预期的错误：{exc}\n\n"
                    f"详细信息已写入日志：{LOG_PATH}"
                )
            messagebox.showerror("转换失败", message, parent=self)
            return

        summary = payload
        assert isinstance(summary, ConversionSummary)
        self._set_output_path(summary.output_path)
        self._last_generated_path = summary.output_path
        self._set_status(
            f"已生成 {summary.case_count:,} 条用例 · {summary.output_path.name}",
            "success",
        )
        self._save_preferences()
        messagebox.showinfo(
            "转换完成",
            "Excel 测试用例已生成。\n\n"
            f"工作表：{summary.sheet_count} 个\n"
            f"用例：{summary.case_count:,} 条\n"
            f"自动合并：{summary.merged_range_count} 处\n"
            "附加字段：用例优先级（P0-P3）、执行情况（下拉，默认留空）\n"
            f"文件：{summary.output_path}\n\n"
            "如需按优先级执行，请先在 Excel 中填写优先级，关闭 Excel 后"
            "点击「开始执行」。",
            parent=self,
        )
        if self.open_after_var.get():
            try:
                open_local_path(summary.output_path)
            except OSError as exc:
                self.logger.warning("无法自动打开生成的文件：%s", exc)
                messagebox.showwarning(
                    "文件已生成",
                    "文件已经生成，但无法自动打开，请手动打开输出文件。",
                    parent=self,
                )

    # ------------------------------------------------------------------
    # 用例执行
    # ------------------------------------------------------------------

    def _start_execution(self) -> None:
        if self._converting or self._execution_window is not None:
            return

        source = self._last_generated_path
        if source is None or not source.is_file():
            initial_dir = self._last_output_dir
            if not Path(initial_dir).is_dir():
                initial_dir = str(Path.home())
            selected = filedialog.askopenfilename(
                parent=self,
                title="选择用于执行的 Excel 用例表",
                initialdir=initial_dir,
                filetypes=[("Excel 工作簿", "*.xlsx"), ("所有文件", "*.*")],
            )
            if not selected:
                return
            source = Path(selected)

        self._set_status("正在读取执行用例…", "working")
        self.update_idletasks()
        try:
            session = load_execution_session(source)
        except ExecutionError as exc:
            self._set_status("读取执行用例失败", "error")
            messagebox.showerror("无法开始执行", str(exc), parent=self)
            return
        except Exception as exc:
            self.logger.exception("读取执行用例失败：%s", source)
            self._set_status("读取执行用例失败", "error")
            messagebox.showerror(
                "无法开始执行",
                f"发生未预期的错误：{exc}\n\n详细信息：{LOG_PATH}",
                parent=self,
            )
            return

        if not any(
            session.counts(scope)[1] > 0
            for scope in SCOPE_LABELS
        ):
            session.close()
            self._last_generated_path = source
            self._last_output_dir = str(source.parent)
            self._save_preferences()
            self._set_status("所有用例均已有执行情况", "ready")
            messagebox.showinfo(
                "无需执行",
                "该 Excel 中的用例都已有执行情况，无需重复执行。\n\n"
                "如需重新执行，请先在 Excel 中清空对应行的「执行情况」列。",
                parent=self,
            )
            return

        dialog = ExecutionScopeDialog(self, session)
        self.wait_window(dialog)
        scope = dialog.result
        if not scope:
            session.close()
            self._set_status("已取消执行", "ready")
            return

        self._last_generated_path = session.path
        self._last_output_dir = str(session.path.parent)
        self._save_preferences()
        self._set_status(f"正在执行：{SCOPE_LABELS.get(scope, scope)}", "working")
        try:
            self._execution_window = ExecutionWindow(
                self,
                session,
                scope,
                on_finished=self._on_execution_finished,
            )
        except Exception as exc:
            self.logger.exception("启动执行窗口失败")
            session.close()
            self._execution_window = None
            self._set_status("启动执行失败", "error")
            messagebox.showerror(
                "无法开始执行",
                f"执行窗口启动失败：{exc}\n\n详细信息：{LOG_PATH}",
                parent=self,
            )

    def _on_execution_finished(self, message: str, saved: bool) -> None:
        self._execution_window = None
        self._set_status(message, "success" if saved else "error")
        self._save_preferences()

    # ------------------------------------------------------------------
    # 状态与生命周期
    # ------------------------------------------------------------------

    def _set_status(self, text: str, kind: str = "ready") -> None:
        colors = {
            "ready": COLOR_MUTED,
            "working": COLOR_BLUE,
            "success": COLOR_GREEN,
            "error": COLOR_RED,
        }
        dot_colors = {
            "ready": COLOR_GREEN,
            "working": COLOR_BLUE,
            "success": COLOR_GREEN,
            "error": COLOR_RED,
        }
        self.status_var.set(text)
        self._status_label.configure(fg=colors.get(kind, COLOR_MUTED))
        self._status_dot.itemconfigure(
            self._status_dot_id, fill=dot_colors.get(kind, COLOR_GREEN)
        )

    def _save_preferences(self) -> None:
        headers = [var.get() for var in self.header_vars] if self.header_vars else self._initial_headers
        self._settings["headers"] = headers
        self._initial_headers = list(headers)
        self._settings["open_after_export"] = bool(self.open_after_var.get())
        self._settings["last_input_dir"] = self._last_input_dir
        self._settings["last_output_dir"] = self._last_output_dir
        self._settings["last_export_path"] = (
            str(self._last_generated_path) if self._last_generated_path else ""
        )
        save_settings(self._settings)

    def report_callback_exception(self, exc, value, tb) -> None:  # type: ignore[override]
        self.logger.error(
            "界面回调发生未捕获异常",
            exc_info=(exc, value, tb),
        )
        detail = "".join(traceback.format_exception(exc, value, tb))[-1500:]
        try:
            messagebox.showerror(
                "程序错误",
                "界面操作出现了未预期的错误，当前操作可能未完成。\n\n"
                f"{value}\n\n详细信息：{LOG_PATH}\n\n{detail}",
                parent=self,
            )
        except Exception:
            pass

    def _on_close(self) -> None:
        if self._execution_window is not None:
            try:
                self._execution_window.lift()
                self._execution_window.focus_force()
            except tk.TclError:
                pass
            return
        if self._converting:
            if not messagebox.askyesno(
                "正在转换",
                "Excel 正在生成中，确定要退出吗？",
                parent=self,
            ):
                return
        self._save_preferences()
        self.destroy()


# ----------------------------------------------------------------------
# 小工具
# ----------------------------------------------------------------------


def _middle_ellipsis(text: str, limit: int) -> str:
    if len(text) <= limit:
        return text
    if limit <= 3:
        return text[:limit]
    head = (limit - 1) // 2
    tail = limit - 1 - head
    return f"{text[:head]}…{text[-tail:]}"


def _truncate_visual(text: str, limit: int) -> str:
    """按显示宽度截断，避免长文件名把选择区域撑成两行。"""

    if _display_width(text) <= limit:
        return text
    result = ""
    target = max(1, limit - 1)
    width = 0
    for char in text:
        char_width = 2 if _display_width(char) >= 2 else 1
        if width + char_width > target:
            break
        result += char
        width += char_width
    return f"{result}…"


def _display_width(text: str) -> int:
    width = 0
    for char in text:
        width += 2 if unicodedata.east_asian_width(char) in ("W", "F") else 1
    return max(width, 0)
