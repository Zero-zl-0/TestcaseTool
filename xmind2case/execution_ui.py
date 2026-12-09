"""用例执行相关的两个弹出窗口。"""

from __future__ import annotations

import time
import tkinter as tk
from tkinter import messagebox, ttk
from typing import Callable

from .execution import (
    HOTKEY_STATUSES,
    SCOPE_ALL,
    SCOPE_LABELS,
    STATUS_BLOCKED,
    STATUS_FAIL,
    STATUS_PASS,
    STATUS_SKIP,
    ExecutionError,
    ExecutionGroup,
    ExecutionSession,
    available_scopes,
)
from .runtime import open_local_path, resource_path

FONT_FAMILY = "Microsoft YaHei UI"

COLOR_BG = "#EDF2F8"
COLOR_CARD = "#FFFFFF"
COLOR_INK = "#1D2B3F"
COLOR_MUTED = "#69788C"
COLOR_FAINT = "#8E9BAD"
COLOR_BORDER = "#DCE4EF"
COLOR_PRIMARY = "#173B5E"
COLOR_PRIMARY_HOVER = "#22527B"
COLOR_SOFT = "#F5F8FC"
COLOR_GREEN = "#267A62"
COLOR_GREEN_SOFT = "#E9F5F0"
COLOR_RED = "#B54747"
COLOR_RED_SOFT = "#FBEEEE"
COLOR_AMBER = "#9A651C"
COLOR_AMBER_SOFT = "#FBF3E7"

KEY_COLORS = {
    "F1": (COLOR_GREEN, COLOR_GREEN_SOFT),
    "F2": (COLOR_RED, COLOR_RED_SOFT),
    "F3": (COLOR_AMBER, COLOR_AMBER_SOFT),
    "F4": (COLOR_MUTED, "#F1F3F6"),
}
KEY_LABELS = {
    "F1": "已通过",
    "F2": "不通过",
    "F3": "无法执行",
    "F4": "无须测试",
}


class ExecutionScopeDialog(tk.Toplevel):
    """选择 全量 / P0 / P0+P1 范围。"""

    def __init__(self, parent: tk.Misc, session: ExecutionSession) -> None:
        super().__init__(parent)
        self.session = session
        self.result: str | None = None
        self.scope_var = tk.StringVar(value="")
        self._scope_rows: dict[str, dict[str, tk.Widget]] = {}
        self._scope_info = {
            scope: (label, total, pending)
            for scope, label, total, pending in available_scopes(session)
        }
        self._selectable = {
            scope
            for scope, (_label, _total, pending) in self._scope_info.items()
            if pending > 0
        }
        if self._selectable:
            if self._scope_info[SCOPE_ALL][2] > 0:
                self.scope_var.set(SCOPE_ALL)
            else:
                self.scope_var.set(next(iter(self._selectable)))

        self.title("开始执行用例")
        _apply_window_icon(self)
        self.configure(bg=COLOR_BG)
        self.resizable(False, False)
        self.transient(parent)
        self.protocol("WM_DELETE_WINDOW", self._cancel)
        self.bind("<Escape>", lambda _event: self._cancel())
        self.bind("<Return>", lambda _event: self._confirm())

        self._build()
        self._center(parent, 720, 610)
        self.grab_set()
        self.after(80, self.focus_force)

    def _build(self) -> None:
        header = tk.Frame(self, bg=COLOR_PRIMARY, height=72)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(
            header,
            text="开始执行用例",
            bg=COLOR_PRIMARY,
            fg="#FFFFFF",
            font=(FONT_FAMILY, 15, "bold"),
            anchor="w",
        ).pack(side="left", padx=22, pady=(13, 0), anchor="nw")
        tk.Label(
            header,
            text="选择执行范围，随后进入逐条标注窗口",
            bg=COLOR_PRIMARY,
            fg="#BFD1E6",
            font=(FONT_FAMILY, 8),
            anchor="w",
        ).place(x=23, y=45)

        body = tk.Frame(self, bg=COLOR_BG)
        body.pack(fill="both", expand=True, padx=18, pady=14)
        card = tk.Frame(
            body,
            bg=COLOR_CARD,
            highlightbackground=COLOR_BORDER,
            highlightthickness=1,
        )
        card.pack(fill="both", expand=True)
        inner = tk.Frame(card, bg=COLOR_CARD)
        inner.pack(fill="both", expand=True, padx=22, pady=16)

        tk.Label(
            inner,
            text="执行文件",
            bg=COLOR_CARD,
            fg=COLOR_MUTED,
            font=(FONT_FAMILY, 8, "bold"),
            anchor="w",
        ).pack(fill="x")
        file_box = tk.Frame(inner, bg=COLOR_SOFT)
        file_box.pack(fill="x", pady=(5, 0))
        tk.Label(
            file_box,
            text=self.session.path.name,
            bg=COLOR_SOFT,
            fg=COLOR_INK,
            font=(FONT_FAMILY, 10, "bold"),
            anchor="w",
        ).pack(fill="x", padx=11, pady=(8, 0))
        tk.Label(
            file_box,
            text=str(self.session.path),
            bg=COLOR_SOFT,
            fg=COLOR_FAINT,
            font=(FONT_FAMILY, 8),
            anchor="w",
            justify="left",
            wraplength=620,
        ).pack(fill="x", padx=11, pady=(2, 8))
        tk.Label(
            inner,
            text=(
                f"{self.session.sheet_count} 个工作表 · "
                f"{len(self.session.cases):,} 条用例"
            ),
            bg=COLOR_CARD,
            fg=COLOR_MUTED,
            font=(FONT_FAMILY, 8),
            anchor="w",
        ).pack(fill="x", pady=(5, 0))

        tk.Label(
            inner,
            text="执行范围",
            bg=COLOR_CARD,
            fg=COLOR_INK,
            font=(FONT_FAMILY, 10, "bold"),
            anchor="w",
        ).pack(fill="x", pady=(14, 4))

        for scope, (label, total, pending) in self._scope_info.items():
            enabled = pending > 0
            row = tk.Frame(
                inner,
                bg="#F8FAFD" if enabled else "#FBFCFE",
                highlightbackground=COLOR_BORDER,
                highlightthickness=1,
                cursor="hand2" if enabled else "arrow",
            )
            row.pack(fill="x", pady=3)
            radio = tk.Radiobutton(
                row,
                text=label,
                variable=self.scope_var,
                value=scope,
                command=self._update_start_state,
                bg=row.cget("bg"),
                activebackground=row.cget("bg"),
                fg=COLOR_INK if enabled else COLOR_FAINT,
                selectcolor=COLOR_CARD,
                font=(FONT_FAMILY, 10, "bold" if enabled else "normal"),
                anchor="w",
                padx=8,
                pady=7,
                borderwidth=0,
                highlightthickness=0,
                cursor="hand2" if enabled else "arrow",
                state="normal" if enabled else "disabled",
                disabledforeground=COLOR_FAINT,
            )
            radio.pack(side="left", fill="x", expand=True)
            if pending > 0:
                count_text = f"待执行 {pending:,} 条 / 共 {total:,} 条"
            elif total > 0:
                count_text = "已全部执行"
            else:
                count_text = "没有符合条件的用例"
            count_label = tk.Label(
                row,
                text=count_text,
                bg=row.cget("bg"),
                fg=COLOR_GREEN if pending > 0 else COLOR_FAINT,
                font=(FONT_FAMILY, 8),
            )
            count_label.pack(side="right", padx=12)
            self._scope_rows[scope] = {
                "row": row,
                "radio": radio,
                "count": count_label,
            }
            if enabled:
                row.bind("<Button-1>", lambda _event, value=scope: self._select(value))
                count_label.bind(
                    "<Button-1>", lambda _event, value=scope: self._select(value)
                )

        has_priority = any(case.priority for case in self.session.cases)
        if not has_priority:
            priority_note = (
                "当前表格没有填写任何用例优先级，因此 P0 / P0+P1 范围为空。"
                "如需按优先级执行，请先在 Excel 的「用例优先级」列填写并保存。"
            )
            priority_fg = COLOR_AMBER
        else:
            priority_note = (
                "P0 / P0+P1 按 Excel 中「用例优先级」列筛选；"
                "未填写优先级的用例只会出现在全量执行中。"
            )
            priority_fg = COLOR_FAINT
        tk.Label(
            inner,
            text=priority_note,
            bg=COLOR_CARD,
            fg=priority_fg,
            font=(FONT_FAMILY, 8),
            anchor="w",
            justify="left",
            wraplength=620,
        ).pack(fill="x", pady=(8, 0))
        tk.Label(
            inner,
            text=(
                "执行情况会实时保存到该 Excel。开始前请关闭正在打开此文件的 Excel，"
                "否则无法写入。"
            ),
            bg=COLOR_CARD,
            fg=COLOR_FAINT,
            font=(FONT_FAMILY, 8),
            anchor="w",
            justify="left",
            wraplength=620,
        ).pack(fill="x", pady=(5, 0))

        footer = tk.Frame(inner, bg=COLOR_CARD)
        footer.pack(fill="x", pady=(14, 0))
        if not self._selectable:
            tk.Label(
                footer,
                text="所有用例均已有执行情况，无需重复执行。",
                bg=COLOR_CARD,
                fg=COLOR_AMBER,
                font=(FONT_FAMILY, 8),
                anchor="w",
            ).pack(side="left")
        self.start_button = tk.Button(
            footer,
            text="开始执行  ▶",
            command=self._confirm,
            bg=COLOR_PRIMARY,
            fg="#FFFFFF",
            activebackground=COLOR_PRIMARY_HOVER,
            activeforeground="#FFFFFF",
            disabledforeground="#C9D4E1",
            font=(FONT_FAMILY, 10, "bold"),
            relief="flat",
            bd=0,
            padx=20,
            pady=7,
            cursor="hand2" if self._selectable else "arrow",
            state="normal" if self._selectable else "disabled",
        )
        self.start_button.pack(side="right")
        tk.Button(
            footer,
            text="取消",
            command=self._cancel,
            bg="#EEF3F9",
            fg=COLOR_MUTED,
            activebackground="#E2EBF5",
            activeforeground=COLOR_INK,
            font=(FONT_FAMILY, 9),
            relief="flat",
            bd=0,
            padx=16,
            pady=7,
            cursor="hand2",
        ).pack(side="right", padx=(0, 8))

    def _select(self, scope: str) -> None:
        if scope not in self._selectable:
            return
        self.scope_var.set(scope)
        self._update_start_state()

    def _update_start_state(self) -> None:
        scope = self.scope_var.get()
        enabled = scope in self._selectable and self._scope_info[scope][2] > 0
        self.start_button.configure(
            state="normal" if enabled else "disabled",
            cursor="hand2" if enabled else "arrow",
        )

    def _confirm(self) -> None:
        scope = self.scope_var.get()
        if scope not in self._selectable:
            return
        if self._scope_info[scope][2] <= 0:
            return
        self.result = scope
        self.destroy()

    def _cancel(self) -> None:
        self.result = None
        self.destroy()

    def _center(self, parent: tk.Misc, width: int, height: int) -> None:
        self.update_idletasks()
        parent.update_idletasks()
        width = max(
            width,
            min(int(self.winfo_screenwidth() * 0.95), self.winfo_reqwidth() + 12),
        )
        height = max(
            height,
            min(int(self.winfo_screenheight() * 0.92), self.winfo_reqheight() + 12),
        )
        x = parent.winfo_rootx() + max(0, (parent.winfo_width() - width) // 2)
        y = parent.winfo_rooty() + max(0, (parent.winfo_height() - height) // 2)
        self.geometry(f"{width}x{height}+{x}+{y}")


class ExecutionWindow(tk.Toplevel):
    """逐子模块执行用例的小窗口。"""

    def __init__(
        self,
        parent: tk.Misc,
        session: ExecutionSession,
        scope: str,
        on_finished: Callable[[str, bool], None] | None = None,
    ) -> None:
        super().__init__(parent)
        self.session = session
        self.scope = scope
        self.groups = session.groups_for_scope(scope)
        self.group_index = 0
        self.completed = False
        self._closed = False
        self._last_save_ok = True
        self._save_error_shown = False
        self._on_finished = on_finished
        self._group: ExecutionGroup | None = None
        self._summary_message = ""
        self._summary_saved = False

        self.title("用例执行")
        _apply_window_icon(self)
        self.configure(bg=COLOR_BG)
        self.minsize(790, 570)
        self.transient(parent)
        self.protocol("WM_DELETE_WINDOW", self._on_close_request)
        self._configure_styles()
        self._build()
        self._center(parent, 840, 640)
        self._bind_keys()
        self.grab_set()
        self.after(80, self._activate)
        if self.groups:
            self._show_group(0)
        else:
            self.after(80, self._finish)

    def _configure_styles(self) -> None:
        style = ttk.Style(self)
        style.configure(
            "Executor.Treeview",
            background=COLOR_CARD,
            fieldbackground=COLOR_CARD,
            foreground=COLOR_INK,
            rowheight=34,
            font=(FONT_FAMILY, 10),
            borderwidth=0,
            relief="flat",
        )
        style.configure(
            "Executor.Treeview.Heading",
            background="#F1F5FA",
            foreground="#516176",
            font=(FONT_FAMILY, 9, "bold"),
            relief="flat",
            borderwidth=0,
            padding=(8, 8),
        )
        style.map(
            "Executor.Treeview.Heading",
            background=[("active", "#EAF0F7")],
        )

    def _build(self) -> None:
        header = tk.Frame(self, bg=COLOR_PRIMARY, height=76)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(
            header,
            text="用例执行",
            bg=COLOR_PRIMARY,
            fg="#FFFFFF",
            font=(FONT_FAMILY, 15, "bold"),
            anchor="w",
        ).pack(side="left", padx=22, pady=(12, 0), anchor="nw")
        tk.Label(
            header,
            text=SCOPE_LABELS[self.scope],
            bg=COLOR_PRIMARY,
            fg="#BFD1E6",
            font=(FONT_FAMILY, 8),
            anchor="w",
        ).place(x=23, y=46)
        self.header_counter_var = tk.StringVar(value="")
        tk.Label(
            header,
            textvariable=self.header_counter_var,
            bg="#244C70",
            fg="#D8E7F6",
            font=(FONT_FAMILY, 8),
            padx=10,
            pady=5,
        ).pack(side="right", padx=22)

        self.content = tk.Frame(self, bg=COLOR_BG)
        self.content.pack(fill="both", expand=True, padx=18, pady=12)
        card = tk.Frame(
            self.content,
            bg=COLOR_CARD,
            highlightbackground=COLOR_BORDER,
            highlightthickness=1,
        )
        card.pack(fill="both", expand=True)
        inner = tk.Frame(card, bg=COLOR_CARD)
        inner.pack(fill="both", expand=True, padx=18, pady=14)
        inner.grid_columnconfigure(0, weight=1)
        inner.grid_rowconfigure(2, weight=1)

        group_head = tk.Frame(inner, bg=COLOR_CARD)
        group_head.grid(row=0, column=0, sticky="ew")
        group_head.grid_columnconfigure(0, weight=1)
        self.group_sheet_var = tk.StringVar(value="")
        tk.Label(
            group_head,
            textvariable=self.group_sheet_var,
            bg=COLOR_CARD,
            fg=COLOR_FAINT,
            font=(FONT_FAMILY, 8),
            anchor="w",
        ).grid(row=0, column=0, sticky="w")
        self.group_progress_var = tk.StringVar(value="")
        tk.Label(
            group_head,
            textvariable=self.group_progress_var,
            bg=COLOR_CARD,
            fg=COLOR_MUTED,
            font=(FONT_FAMILY, 8),
            anchor="e",
        ).grid(row=0, column=1, sticky="e")
        self.group_title_var = tk.StringVar(value="")
        tk.Label(
            group_head,
            textvariable=self.group_title_var,
            bg=COLOR_CARD,
            fg=COLOR_INK,
            font=(FONT_FAMILY, 14, "bold"),
            anchor="w",
        ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(2, 0))
        self.group_path_var = tk.StringVar(value="")
        tk.Label(
            group_head,
            textvariable=self.group_path_var,
            bg=COLOR_CARD,
            fg=COLOR_MUTED,
            font=(FONT_FAMILY, 8),
            anchor="w",
            justify="left",
            wraplength=730,
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(3, 0))

        tree_frame = tk.Frame(
            inner,
            bg="#F7F9FC",
            highlightbackground=COLOR_BORDER,
            highlightthickness=1,
        )
        tree_frame.grid(row=2, column=0, sticky="nsew", pady=(9, 0))
        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)
        self.tree = ttk.Treeview(
            tree_frame,
            columns=("marker", "case", "priority", "status"),
            show="headings",
            style="Executor.Treeview",
            selectmode="none",
            height=6,
        )
        self.tree.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(
            tree_frame,
            orient="vertical",
            command=self.tree.yview,
            style="Tree.Vertical.TScrollbar",
        )
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.heading("marker", text="当前")
        self.tree.heading("case", text="用例")
        self.tree.heading("priority", text="优先级")
        self.tree.heading("status", text="执行情况")
        self.tree.column("marker", width=46, minwidth=42, stretch=False, anchor="center")
        self.tree.column("case", width=420, minwidth=220, stretch=True, anchor="w")
        self.tree.column("priority", width=82, minwidth=70, stretch=False, anchor="center")
        self.tree.column("status", width=124, minwidth=106, stretch=False, anchor="center")
        self.tree.tag_configure(
            "current",
            background="#E8F1FB",
            foreground=COLOR_PRIMARY,
            font=(FONT_FAMILY, 10, "bold"),
        )
        self.tree.tag_configure("done_pass", foreground=COLOR_GREEN)
        self.tree.tag_configure("done_fail", foreground=COLOR_RED)
        self.tree.tag_configure("done_blocked", foreground=COLOR_AMBER)
        self.tree.tag_configure("done_skip", foreground=COLOR_MUTED)
        self.tree.tag_configure("pending", foreground=COLOR_INK)

        shortcuts = tk.Frame(inner, bg="#F7FAFD")
        shortcuts.grid(row=3, column=0, sticky="ew", pady=(10, 0))
        for key in ("F1", "F2", "F3", "F4"):
            fg, bg = KEY_COLORS[key]
            item = tk.Frame(shortcuts, bg="#F7FAFD")
            item.pack(side="left", padx=(8, 12))
            tk.Label(
                item,
                text=key,
                bg=bg,
                fg=fg,
                font=(FONT_FAMILY, 8, "bold"),
                padx=6,
                pady=2,
            ).pack(side="left")
            tk.Label(
                item,
                text=KEY_LABELS[key],
                bg="#F7FAFD",
                fg=COLOR_MUTED,
                font=(FONT_FAMILY, 8),
            ).pack(side="left", padx=(5, 0))
        tk.Label(
            shortcuts,
            text="Esc 结束",
            bg="#F7FAFD",
            fg=COLOR_FAINT,
            font=(FONT_FAMILY, 8),
        ).pack(side="right", padx=10)

        footer = tk.Frame(inner, bg=COLOR_CARD)
        footer.grid(row=4, column=0, sticky="ew", pady=(8, 0))
        self.save_status_var = tk.StringVar(value="每条标注后自动保存到 Excel")
        self.save_status_label = tk.Label(
            footer,
            textvariable=self.save_status_var,
            bg=COLOR_CARD,
            fg=COLOR_FAINT,
            font=(FONT_FAMILY, 8),
            anchor="w",
        )
        self.save_status_label.pack(side="left")
        tk.Button(
            footer,
            text="结束执行",
            command=self._on_close_request,
            bg="#EEF3F9",
            fg=COLOR_MUTED,
            activebackground="#E2EBF5",
            activeforeground=COLOR_INK,
            font=(FONT_FAMILY, 8),
            relief="flat",
            bd=0,
            padx=12,
            pady=4,
            cursor="hand2",
        ).pack(side="right")

    def _bind_keys(self) -> None:
        for key, status in HOTKEY_STATUSES.items():
            self.bind(
                f"<{key}>",
                lambda _event, value=status: self._press(value),
            )
        self.bind("<Escape>", lambda _event: self._on_close_request())

    def _activate(self) -> None:
        try:
            self.lift()
            self.focus_force()
        except tk.TclError:
            pass

    def _show_group(self, index: int) -> None:
        if index >= len(self.groups):
            self._finish()
            return
        self.group_index = index
        self._group = self.groups[index]
        group = self._group
        per_group = f"第 {index + 1} / {len(self.groups)} 组"
        self.header_counter_var.set(per_group)
        if self.session.sheet_count > 1:
            self.group_sheet_var.set(f"工作表「{group.sheet_title}」")
        else:
            self.group_sheet_var.set("同子模块用例")
        self.group_title_var.set(group.short_label)
        self.group_path_var.set(group.label)
        self._refresh_group()
        self.title(f"用例执行 - {group.short_label}")

    def _refresh_group(self) -> None:
        group = self._group
        if group is None:
            return
        pending = group.pending_cases
        current = pending[0] if pending else None
        self.group_progress_var.set(
            f"本组 {group.done_count} / {len(group.cases)} 已执行"
        )
        self.tree.delete(*self.tree.get_children())
        current_item: str | None = None
        for case in group.cases:
            marker = "▶" if case is current else ("✓" if case.is_done else "")
            tag = _row_tag(case.status, is_current=case is current)
            item = self.tree.insert(
                "",
                "end",
                values=(
                    marker,
                    case.case_name,
                    case.priority or "—",
                    case.status or "待执行",
                ),
                tags=(tag,),
            )
            if case is current:
                current_item = item
        if current_item:
            self.tree.see(current_item)
        elif group.cases:
            self.tree.see(self.tree.get_children()[-1])

    def _press(self, status: str) -> str:
        if self.completed or self._closed or self._group is None:
            return "break"
        group = self._group
        pending = group.pending_cases
        if not pending:
            self._advance_group()
            return "break"
        case = pending[0]
        self.session.mark_case(case, status)
        self._persist()
        if not group.pending_cases:
            self._advance_group()
        else:
            self._refresh_group()
        return "break"

    def _advance_group(self) -> None:
        next_index = self.group_index + 1
        if next_index >= len(self.groups):
            self._finish()
        else:
            self._show_group(next_index)

    def _persist(self) -> bool:
        try:
            self.session.save()
        except ExecutionError as exc:
            self._last_save_ok = False
            self.save_status_var.set("自动保存失败：请关闭占用该文件的 Excel")
            self.save_status_label.configure(fg=COLOR_RED)
            if not self._save_error_shown:
                self._save_error_shown = True
                messagebox.showerror("保存执行结果失败", str(exc), parent=self)
            return False
        else:
            self._last_save_ok = True
            self._save_error_shown = False
            self.save_status_var.set(
                f"已保存  {time.strftime('%H:%M:%S')}"
            )
            self.save_status_label.configure(fg=COLOR_GREEN)
            return True

    def _finish(self) -> None:
        if self.completed:
            return
        self.completed = True
        self._persist()
        counts = self.session.status_counts(self.scope)
        total = sum(counts.values())
        save_ok = self._last_save_ok
        if save_ok:
            self._summary_message = (
                f"执行完成 · 结果已保存至 {self.session.path.name}"
            )
            self._summary_saved = True
        else:
            self._summary_message = "执行完成，但执行结果尚未成功保存"
            self._summary_saved = False
        self._show_completion(counts, total, save_ok)

    def _show_completion(
        self,
        counts: dict[str, int],
        total: int,
        save_ok: bool,
    ) -> None:
        self.content.pack_forget()
        completion = tk.Frame(self, bg=COLOR_BG)
        completion.pack(fill="both", expand=True, padx=18, pady=14)
        card = tk.Frame(
            completion,
            bg=COLOR_CARD,
            highlightbackground=COLOR_BORDER,
            highlightthickness=1,
        )
        card.pack(fill="both", expand=True)
        inner = tk.Frame(card, bg=COLOR_CARD)
        inner.pack(fill="both", expand=True, padx=30, pady=22)

        icon = tk.Canvas(
            inner,
            width=64,
            height=64,
            bg=COLOR_CARD,
            highlightthickness=0,
            bd=0,
        )
        icon.pack(pady=(6, 0))
        icon.create_oval(2, 2, 62, 62, fill=COLOR_GREEN_SOFT, outline="")
        icon.create_text(
            32,
            31,
            text="✓",
            fill=COLOR_GREEN,
            font=(FONT_FAMILY, 24, "bold"),
        )
        tk.Label(
            inner,
            text="执行完成",
            bg=COLOR_CARD,
            fg=COLOR_INK,
            font=(FONT_FAMILY, 16, "bold"),
        ).pack(pady=(8, 0))
        tk.Label(
            inner,
            text=f"{SCOPE_LABELS[self.scope]} · 共 {total:,} 条用例",
            bg=COLOR_CARD,
            fg=COLOR_MUTED,
            font=(FONT_FAMILY, 9),
        ).pack(pady=(4, 0))

        stats = tk.Frame(inner, bg=COLOR_CARD)
        stats.pack(pady=(16, 0))
        for status, color, soft in (
            (STATUS_PASS, COLOR_GREEN, COLOR_GREEN_SOFT),
            (STATUS_FAIL, COLOR_RED, COLOR_RED_SOFT),
            (STATUS_BLOCKED, COLOR_AMBER, COLOR_AMBER_SOFT),
            (STATUS_SKIP, COLOR_MUTED, "#F1F3F6"),
        ):
            box = tk.Frame(stats, bg=soft)
            box.pack(side="left", padx=5)
            tk.Label(
                box,
                text=status,
                bg=soft,
                fg=color,
                font=(FONT_FAMILY, 8),
                padx=12,
                pady=4,
            ).pack()
            tk.Label(
                box,
                text=f"{counts.get(status, 0):,}",
                bg=soft,
                fg=color,
                font=(FONT_FAMILY, 15, "bold"),
                padx=12,
            ).pack(pady=(0, 5))
        if counts.get("其他", 0):
            box = tk.Frame(stats, bg="#F1F3F6")
            box.pack(side="left", padx=5)
            tk.Label(
                box,
                text="其他",
                bg="#F1F3F6",
                fg=COLOR_MUTED,
                font=(FONT_FAMILY, 8),
                padx=12,
                pady=4,
            ).pack()
            tk.Label(
                box,
                text=f"{counts['其他']:,}",
                bg="#F1F3F6",
                fg=COLOR_MUTED,
                font=(FONT_FAMILY, 15, "bold"),
                padx=12,
            ).pack(pady=(0, 5))

        tk.Label(
            inner,
            text=str(self.session.path),
            bg=COLOR_CARD,
            fg=COLOR_FAINT,
            font=(FONT_FAMILY, 8),
            wraplength=650,
            justify="center",
        ).pack(pady=(14, 0))
        self._completion_save_label = tk.Label(
            inner,
            text=(
                "执行情况已写入 Excel。"
                if save_ok
                else "执行情况尚未保存。请关闭 Excel 后点击“重试保存”。"
            ),
            bg=COLOR_CARD,
            fg=COLOR_GREEN if save_ok else COLOR_RED,
            font=(FONT_FAMILY, 8),
        )
        self._completion_save_label.pack(pady=(4, 0))

        buttons = tk.Frame(inner, bg=COLOR_CARD)
        buttons.pack(pady=(20, 0))
        tk.Button(
            buttons,
            text="打开 Excel",
            command=self._open_excel,
            bg=COLOR_PRIMARY,
            fg="#FFFFFF",
            activebackground=COLOR_PRIMARY_HOVER,
            activeforeground="#FFFFFF",
            font=(FONT_FAMILY, 9, "bold"),
            relief="flat",
            bd=0,
            padx=18,
            pady=7,
            cursor="hand2",
        ).pack(side="left", padx=(0, 8))
        self._retry_button: tk.Button | None = None
        if not save_ok:
            self._retry_button = tk.Button(
                buttons,
                text="重试保存",
                command=self._retry_save,
                bg="#EEF3F9",
                fg=COLOR_PRIMARY,
                activebackground="#E2EBF5",
                font=(FONT_FAMILY, 9),
                relief="flat",
                bd=0,
                padx=16,
                pady=7,
                cursor="hand2",
            )
            self._retry_button.pack(side="left", padx=(0, 8))
        tk.Button(
            buttons,
            text="关闭",
            command=self._on_close_request,
            bg="#EEF3F9",
            fg=COLOR_MUTED,
            activebackground="#E2EBF5",
            activeforeground=COLOR_INK,
            font=(FONT_FAMILY, 9),
            relief="flat",
            bd=0,
            padx=18,
            pady=7,
            cursor="hand2",
        ).pack(side="left")
        self.focus_force()

    def _retry_save(self) -> None:
        try:
            self.session.save()
        except ExecutionError as exc:
            messagebox.showerror(
                "保存失败",
                f"{exc}\n\n请确认 Excel 已关闭后重试。",
                parent=self,
            )
            return
        self._last_save_ok = True
        self._summary_saved = True
        self._summary_message = (
            f"执行完成 · 结果已保存至 {self.session.path.name}"
        )
        self._completion_save_label.configure(
            text="执行情况已写入 Excel。",
            fg=COLOR_GREEN,
        )
        if self._retry_button is not None:
            self._retry_button.pack_forget()
            self._retry_button = None
        messagebox.showinfo("保存成功", "执行情况已写入 Excel。", parent=self)

    def _open_excel(self) -> None:
        if not self._last_save_ok:
            if not messagebox.askyesno(
                "尚未保存",
                "执行结果尚未保存成功，仍要打开 Excel 吗？",
                parent=self,
            ):
                return
        try:
            open_local_path(self.session.path)
        except OSError as exc:
            messagebox.showerror("无法打开 Excel", str(exc), parent=self)

    def _on_close_request(self) -> None:
        if self._closed:
            return
        if not self.completed:
            if not messagebox.askyesno(
                "结束执行",
                "仍有未执行的用例。确定结束吗？\n已标注的执行情况会保存。",
                parent=self,
            ):
                return
            saved = self._persist()
            self._summary_saved = saved
            self._summary_message = (
                f"已结束执行 · 结果已保存至 {self.session.path.name}"
                if saved
                else "已结束执行，但结果尚未成功保存"
            )
            if not saved:
                if not messagebox.askyesno(
                    "保存失败",
                    "执行结果尚未成功保存，仍要关闭吗？",
                    parent=self,
                ):
                    return
        else:
            if not self._last_save_ok:
                if not messagebox.askyesno(
                    "保存失败",
                    "执行结果尚未成功保存，仍要关闭吗？",
                    parent=self,
                ):
                    return
        self._close()

    def _close(self) -> None:
        if self._closed:
            return
        self._closed = True
        try:
            self.grab_release()
        except tk.TclError:
            pass
        try:
            self.session.close()
        finally:
            self.destroy()
        if self._on_finished is not None:
            self._on_finished(
                self._summary_message or "执行结束",
                self._summary_saved,
            )

    def _center(self, parent: tk.Misc, width: int, height: int) -> None:
        self.update_idletasks()
        parent.update_idletasks()
        width = max(width, min(int(self.winfo_screenwidth() * 0.95), self.winfo_reqwidth() + 12))
        height = max(height, min(int(self.winfo_screenheight() * 0.92), self.winfo_reqheight() + 12))
        x = parent.winfo_rootx() + max(0, (parent.winfo_width() - width) // 2)
        y = parent.winfo_rooty() + max(0, (parent.winfo_height() - height) // 2)
        self.geometry(f"{width}x{height}+{x}+{y}")


def _apply_window_icon(window: tk.Toplevel) -> None:
    try:
        icon = resource_path("assets/app.ico")
        if icon.exists():
            window.iconbitmap(str(icon))
    except (tk.TclError, OSError):
        pass


def _row_tag(status: str, is_current: bool) -> str:
    if is_current:
        return "current"
    if status == STATUS_PASS:
        return "done_pass"
    if status == STATUS_FAIL:
        return "done_fail"
    if status == STATUS_BLOCKED:
        return "done_blocked"
    if status == STATUS_SKIP:
        return "done_skip"
    return "pending"
