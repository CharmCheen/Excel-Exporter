from __future__ import annotations

from datetime import datetime
import json
import os
from pathlib import Path
import queue
import re
import sys
import threading
import traceback
import unicodedata
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from excel_exporter import (
    ExcelExporterError,
    build_auto_mapping,
    build_export_summary,
    export_selected_records,
    format_key,
    get_sheet_names,
    get_target_existing_keys,
    normalize_header,
    normalize_text,
    read_headers,
    read_records,
    ExportSummary,
)

APP_TITLE = "Excel 单号指定导出工具"
APP_VERSION = "2.0.0"


def config_path() -> Path:
    base = Path(os.getenv("APPDATA") or Path.home())
    return base / "ExcelNOExporter" / "config.json"


# ── 状态枚举 ──────────────────────────────────────────────
STATE_IDLE = "idle"            # 刚启动，或路径变化后
STATE_ANALYZED = "analyzed"    # 已分析表头，可确认主键
STATE_CONFIRMED = "confirmed"  # 已确认主键，可加载数据
STATE_PARSING = "parsing"      # 正在解析/加载源数据
STATE_LOADED = "loaded"        # 已加载数据，可编辑
STATE_EXPORTING = "exporting"  # 正在导出
STATE_EXPORTED = "exported"    # 导出完成


class ExcelNOExporterApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_TITLE} v{APP_VERSION}")
        self.geometry("1280x860")
        self.minsize(1100, 720)

        # ── 核心数据 ──
        self.a_records: list = []
        self.a_headers: list[str] = []
        self.b_headers: list[str] = []
        self.key_groups: dict[str, list] = {}  # key → [ExcelRecord...]
        self.selected_keys: set[str] = set()
        self.field_mapping: dict[str, str | None] = {}
        self.export_summary: ExportSummary | None = None

        # ── 状态机 ──
        self._state = STATE_IDLE
        self._search_after_id: str | None = None
        self._export_results: queue.Queue = queue.Queue()
        self._export_thread: threading.Thread | None = None
        self._progress_q: queue.Queue = queue.Queue()
        self._load_thread: threading.Thread | None = None
        self._progress_poll_id: str | None = None
        # 用于映射下拉框的源字段列表
        self._a_field_options: list[str] = []
        self._b_field_options: list[str] = []

        self._build_ui()
        self._set_state(STATE_IDLE)
        self._load_config()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ════════════════════════════════════════════════════════
    #  状态管理
    # ════════════════════════════════════════════════════════

    def _set_state(self, state: str):
        self._state = state
        self._update_controls()

    def _invalidate(self, new_state: str = STATE_IDLE):
        """上游参数变化时清空下游数据并重置状态。"""
        if self._state in (STATE_PARSING, STATE_EXPORTING):
            return
        states_order = {STATE_IDLE: 0, STATE_ANALYZED: 1, STATE_CONFIRMED: 2,
                        STATE_PARSING: 2, STATE_LOADED: 3, STATE_EXPORTED: 4}
        current_level = states_order.get(self._state, 0)
        target_level = states_order.get(new_state, 0)
        if new_state == STATE_IDLE:
            self.a_headers.clear()
            self.b_headers.clear()
            self._a_field_options.clear()
            self._b_field_options.clear()
            self.a_key_combo["values"] = ()
            self.b_key_combo["values"] = ()

        if current_level > target_level or new_state in (STATE_IDLE, STATE_ANALYZED):
            self.a_records.clear()
            self.key_groups.clear()
            self.selected_keys.clear()
            self.field_mapping.clear()
            self.export_summary = None
        # 即使当前已经处于目标状态，也必须刷新控件，例如首次填写路径。
        self._set_state(new_state)

    def _is_busy(self) -> bool:
        return self._state in (STATE_PARSING, STATE_EXPORTING)

    # ════════════════════════════════════════════════════════
    #  UI 构建
    # ════════════════════════════════════════════════════════

    def _build_ui(self):
        self.columnconfigure(0, weight=1)

        # ── 第1行：源文件和目标文件并排 ──
        top_frame = ttk.Frame(self)
        top_frame.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 4))
        top_frame.columnconfigure(0, weight=1)
        top_frame.columnconfigure(1, weight=1)

        self._build_source_card(top_frame)
        self._build_target_card(top_frame)

        # ── 第2行：步骤提示 ──
        self.step_var = tk.StringVar(value="步骤1: 请选择源数据文件和目标模板文件")
        step_label = ttk.Label(
            self, textvariable=self.step_var,
            font=("", 10, "bold")
        )
        step_label.grid(row=1, column=0, sticky="w", padx=16, pady=(0, 2))

        # ── 第3行：主内容区（选择 + 映射） ──
        main = ttk.Panedwindow(self, orient="horizontal")
        main.grid(row=2, column=0, sticky="nsew", padx=10, pady=4)
        self.rowconfigure(2, weight=1)

        left = ttk.Frame(main)
        right = ttk.Frame(main)
        main.add(left, weight=3)
        main.add(right, weight=2)

        self._build_selection_panel(left)
        self._build_mapping_panel(right)

        # ── 第4行：导出 ──
        self._build_export_bar()

    def _build_source_card(self, parent):
        card = ttk.LabelFrame(parent, text="原始数据表（源）")
        card.grid(row=0, column=0, sticky="nsew", padx=(0, 5))
        card.columnconfigure(1, weight=1)

        ttk.Label(card, text="文件").grid(row=0, column=0, sticky="w", padx=6, pady=3)
        self.a_path_var = tk.StringVar()
        self.a_path_entry = ttk.Entry(card, textvariable=self.a_path_var)
        self.a_path_entry.grid(row=0, column=1, columnspan=2, sticky="ew", padx=6, pady=3)
        self.a_browse_btn = ttk.Button(card, text="浏览…", command=self._browse_a)
        self.a_browse_btn.grid(row=0, column=3, padx=6, pady=3)
        self.a_path_var.trace_add("write", lambda *_: self._on_a_path_change())
        self.a_path_entry.bind("<FocusOut>", lambda e: self._commit_path("a"))
        self.a_path_entry.bind("<Return>", lambda e: self._commit_path("a"))

        ttk.Label(card, text="工作表").grid(row=1, column=0, sticky="w", padx=6, pady=3)
        self.a_sheet_var = tk.StringVar()
        self.a_sheet_combo = ttk.Combobox(card, textvariable=self.a_sheet_var, state="readonly")
        self.a_sheet_combo.grid(row=1, column=1, sticky="ew", padx=6, pady=3)
        self.a_sheet_combo.bind("<<ComboboxSelected>>", lambda e: self._invalidate(STATE_IDLE))

        ttk.Label(card, text="表头行").grid(row=1, column=2, sticky="e", padx=6, pady=3)
        self.a_header_row_var = tk.IntVar(value=1)
        self.a_header_spin = ttk.Spinbox(card, from_=1, to=1000, textvariable=self.a_header_row_var, width=6)
        self.a_header_spin.grid(row=1, column=3, sticky="w", padx=6, pady=3)
        self.a_header_row_var.trace_add("write", lambda *_: self._invalidate(STATE_IDLE))

        ttk.Label(card, text="主键字段").grid(row=2, column=0, sticky="w", padx=6, pady=3)
        self.a_key_var = tk.StringVar(value="")
        self.a_key_combo = ttk.Combobox(card, textvariable=self.a_key_var, state="readonly")
        self.a_key_combo.grid(row=2, column=1, columnspan=3, sticky="ew", padx=6, pady=3)
        self.a_key_combo.bind("<<ComboboxSelected>>", lambda e: self._invalidate(STATE_ANALYZED))

        self.a_info_var = tk.StringVar(value="")
        ttk.Label(card, textvariable=self.a_info_var, foreground="gray").grid(
            row=3, column=0, columnspan=4, sticky="w", padx=6, pady=(0, 4)
        )

        # 操作按钮
        btn_row = ttk.Frame(card)
        btn_row.grid(row=4, column=0, columnspan=4, sticky="ew", padx=6, pady=(2, 6))
        self.analyze_btn = ttk.Button(btn_row, text="分析表结构", command=self._analyze_structure)
        self.analyze_btn.pack(side="left")
        self.confirm_btn = ttk.Button(btn_row, text="确认并加载数据", command=self._confirm_and_load)
        self.confirm_btn.pack(side="left", padx=(6, 0))

    def _build_target_card(self, parent):
        card = ttk.LabelFrame(parent, text="目标格式表（模板）")
        card.grid(row=0, column=1, sticky="nsew", padx=(5, 0))
        card.columnconfigure(1, weight=1)

        ttk.Label(card, text="文件").grid(row=0, column=0, sticky="w", padx=6, pady=3)
        self.b_path_var = tk.StringVar()
        self.b_path_entry = ttk.Entry(card, textvariable=self.b_path_var)
        self.b_path_entry.grid(row=0, column=1, columnspan=2, sticky="ew", padx=6, pady=3)
        self.b_browse_btn = ttk.Button(card, text="浏览…", command=self._browse_b)
        self.b_browse_btn.grid(row=0, column=3, padx=6, pady=3)
        self.b_path_var.trace_add("write", lambda *_: self._on_b_path_change())
        self.b_path_entry.bind("<FocusOut>", lambda e: self._commit_path("b"))
        self.b_path_entry.bind("<Return>", lambda e: self._commit_path("b"))

        ttk.Label(card, text="工作表").grid(row=1, column=0, sticky="w", padx=6, pady=3)
        self.b_sheet_var = tk.StringVar()
        self.b_sheet_combo = ttk.Combobox(card, textvariable=self.b_sheet_var, state="readonly")
        self.b_sheet_combo.grid(row=1, column=1, sticky="ew", padx=6, pady=3)
        self.b_sheet_combo.bind("<<ComboboxSelected>>", lambda e: self._invalidate(STATE_IDLE))

        ttk.Label(card, text="表头行").grid(row=1, column=2, sticky="e", padx=6, pady=3)
        self.b_header_row_var = tk.IntVar(value=1)
        self.b_header_spin = ttk.Spinbox(card, from_=1, to=1000, textvariable=self.b_header_row_var, width=6)
        self.b_header_spin.grid(row=1, column=3, sticky="w", padx=6, pady=3)
        self.b_header_row_var.trace_add("write", lambda *_: self._invalidate(STATE_IDLE))

        ttk.Label(card, text="数据起始行").grid(row=2, column=0, sticky="w", padx=6, pady=3)
        self.data_start_row_var = tk.IntVar(value=2)
        self.data_start_spin = ttk.Spinbox(card, from_=2, to=1000000, textvariable=self.data_start_row_var, width=8)
        self.data_start_spin.grid(row=2, column=1, sticky="w", padx=6, pady=3)
        self.data_start_row_var.trace_add("write", lambda *_: self._on_data_start_change())

        ttk.Label(card, text="主键字段").grid(row=2, column=2, sticky="e", padx=6, pady=3)
        self.b_key_var = tk.StringVar(value="")
        self.b_key_combo = ttk.Combobox(card, textvariable=self.b_key_var, state="readonly")
        self.b_key_combo.grid(row=2, column=3, sticky="ew", padx=6, pady=3)
        self.b_key_combo.bind("<<ComboboxSelected>>", lambda e: self._invalidate(STATE_ANALYZED))

        self.b_info_var = tk.StringVar(value="")
        ttk.Label(card, textvariable=self.b_info_var, foreground="gray").grid(
            row=3, column=0, columnspan=4, sticky="w", padx=6, pady=(0, 4)
        )

    def _build_selection_panel(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(2, weight=1)

        # 搜索栏
        search_frame = ttk.Frame(parent)
        search_frame.grid(row=0, column=0, sticky="ew", padx=4, pady=4)
        search_frame.columnconfigure(1, weight=1)
        ttk.Label(search_frame, text="搜索").grid(row=0, column=0, padx=(0, 4))
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *_: self._on_search_change())
        self.search_entry = ttk.Entry(search_frame, textvariable=self.search_var)
        self.search_entry.grid(row=0, column=1, sticky="ew")
        self.search_clear_btn = ttk.Button(search_frame, text="清除", command=self._clear_search)
        self.search_clear_btn.grid(row=0, column=2, padx=(4, 0))
        self.show_selected_var = tk.BooleanVar(value=False)
        self.show_selected_cb = ttk.Checkbutton(
            search_frame, text="仅显示已选", variable=self.show_selected_var,
            command=self._refresh_tree
        )
        self.show_selected_cb.grid(row=0, column=3, padx=(10, 0))

        # 选择按钮
        btn_frame = ttk.Frame(parent)
        btn_frame.grid(row=1, column=0, sticky="ew", padx=4, pady=(0, 4))
        self.select_all_btn = ttk.Button(btn_frame, text="全选所有", command=self._select_all)
        self.select_all_btn.pack(side="left", padx=(0, 3))
        self.select_visible_btn = ttk.Button(btn_frame, text="选择当前筛选", command=self._select_visible)
        self.select_visible_btn.pack(side="left", padx=3)
        self.unselect_visible_btn = ttk.Button(btn_frame, text="取消当前筛选", command=self._unselect_visible)
        self.unselect_visible_btn.pack(side="left", padx=3)
        self.clear_all_btn = ttk.Button(btn_frame, text="全部取消", command=self._clear_selection)
        self.clear_all_btn.pack(side="left", padx=3)

        self.count_var = tk.StringVar(value="已选 0 个编号（0 行明细）")
        ttk.Label(parent, textvariable=self.count_var, foreground="gray").grid(
            row=3, column=0, sticky="w", padx=6, pady=(0, 2)
        )

        # 单号列表
        tree_frame = ttk.Frame(parent)
        tree_frame.grid(row=2, column=0, sticky="nsew", padx=4, pady=2)
        tree_frame.columnconfigure(0, weight=1)
        tree_frame.rowconfigure(0, weight=1)

        self.no_tree = ttk.Treeview(
            tree_frame,
            columns=("selected", "no", "count", "row"),
            show="headings",
            selectmode="browse",
        )
        self.no_tree.heading("selected", text="选")
        self.no_tree.heading("no", text="单号")
        self.no_tree.heading("count", text="明细行")
        self.no_tree.heading("row", text="源行号")
        self.no_tree.column("selected", width=40, anchor="center", stretch=False)
        self.no_tree.column("no", width=200, anchor="w")
        self.no_tree.column("count", width=60, anchor="center", stretch=False)
        self.no_tree.column("row", width=120, anchor="center", stretch=False)
        self.no_tree.grid(row=0, column=0, sticky="nsew")
        tree_scroll = ttk.Scrollbar(tree_frame, orient="vertical", command=self.no_tree.yview)
        tree_scroll.grid(row=0, column=1, sticky="ns")
        self.no_tree.configure(yscrollcommand=tree_scroll.set)
        self.no_tree.bind("<Button-1>", self._on_tree_click)
        self.no_tree.bind("<space>", self._toggle_tree_item)
        self.no_tree.bind("<Double-1>", self._on_tree_double_click)

        # 批量粘贴
        paste_frame = ttk.LabelFrame(parent, text="批量粘贴单号（逗号、空格、换行分隔）")
        paste_frame.grid(row=4, column=0, sticky="ew", padx=4, pady=4)
        paste_frame.columnconfigure(0, weight=1)
        paste_frame.rowconfigure(0, weight=1)
        self.no_text = tk.Text(paste_frame, height=3, wrap="word")
        self.no_text.grid(row=0, column=0, sticky="nsew", padx=4, pady=4)
        paste_scroll = ttk.Scrollbar(paste_frame, orient="vertical", command=self.no_text.yview)
        paste_scroll.grid(row=0, column=2, sticky="ns", padx=(0, 4), pady=4)
        self.no_text.configure(yscrollcommand=paste_scroll.set)
        self.paste_add_btn = ttk.Button(paste_frame, text="追加选择", command=self._select_from_paste)
        self.paste_add_btn.grid(row=0, column=1, padx=4, pady=4, sticky="ns")

    def _build_mapping_panel(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(4, weight=1)

        ttk.Label(parent, text="字段映射（双击可调整来源）",
                  font=("", 10, "bold")).grid(row=0, column=0, sticky="w", padx=4, pady=4)

        map_cols = ("target", "source", "match")
        self.map_tree = ttk.Treeview(
            parent, columns=map_cols, show="headings", selectmode="browse"
        )
        self.map_tree.heading("target", text="目标字段")
        self.map_tree.heading("source", text="数据来源")
        self.map_tree.heading("match", text="匹配方式")
        self.map_tree.column("target", width=160, anchor="w")
        self.map_tree.column("source", width=130, anchor="w")
        self.map_tree.column("match", width=80, anchor="center")
        self.map_tree.grid(row=4, column=0, sticky="nsew")
        map_scroll = ttk.Scrollbar(parent, orient="vertical", command=self.map_tree.yview)
        map_scroll.grid(row=4, column=1, sticky="ns")
        self.map_tree.configure(yscrollcommand=map_scroll.set)
        self.map_tree.bind("<Double-1>", self._on_map_double_click)

        self.map_count_var = tk.StringVar(value="")
        ttk.Label(parent, textvariable=self.map_count_var, foreground="gray").grid(
            row=5, column=0, sticky="w", padx=4, pady=(2, 0)
        )

        self.reset_mapping_btn = ttk.Button(
            parent, text="恢复自动匹配", command=self._reset_mapping
        )
        self.reset_mapping_btn.grid(
            row=6, column=0, sticky="w", padx=4, pady=4
        )

    def _build_export_bar(self):
        bar = ttk.LabelFrame(self, text="进度 / 导出")
        bar.grid(row=3, column=0, sticky="ew", padx=10, pady=(4, 10))
        bar.columnconfigure(1, weight=1)

        ttk.Label(bar, text="输出文件").grid(row=0, column=0, sticky="w", padx=6, pady=4)
        self.output_path_var = tk.StringVar()
        self.output_entry = ttk.Entry(bar, textvariable=self.output_path_var)
        self.output_entry.grid(row=0, column=1, sticky="ew", padx=6, pady=4)
        self.output_browse_btn = ttk.Button(bar, text="选择…", command=self._browse_output)
        self.output_browse_btn.grid(row=0, column=2, padx=6, pady=4)
        self.preview_btn = ttk.Button(bar, text="导出预检查", command=self._preview_export)
        self.preview_btn.grid(row=0, column=3, padx=6, pady=4)
        self.export_btn = ttk.Button(bar, text="确认导出", command=self._start_export)
        self.export_btn.grid(row=0, column=4, padx=6, pady=4)

        self.progress_bar = ttk.Progressbar(bar, mode="indeterminate")
        self.progress_bar.grid(row=1, column=0, columnspan=5, sticky="ew", padx=6, pady=(0, 4))

        self.log_var = tk.StringVar(value="")
        ttk.Label(bar, textvariable=self.log_var, foreground="gray").grid(
            row=2, column=0, columnspan=5, sticky="w", padx=6, pady=(0, 4)
        )

    # ════════════════════════════════════════════════════════
    #  控件启用/禁用
    # ════════════════════════════════════════════════════════

    def _update_controls(self):
        s = self._state

        # 分析之前可操作文件选择
        file_ok = s not in (STATE_PARSING, STATE_EXPORTING)
        self.a_browse_btn.configure(state="normal" if file_ok else "disabled")
        self.b_browse_btn.configure(state="normal" if file_ok else "disabled")
        self.a_path_entry.configure(state="normal" if file_ok else "disabled")
        self.b_path_entry.configure(state="normal" if file_ok else "disabled")
        self.a_sheet_combo.configure(state="readonly" if file_ok else "disabled")
        self.b_sheet_combo.configure(state="readonly" if file_ok else "disabled")
        self.a_header_spin.configure(state="normal" if file_ok else "disabled")
        self.b_header_spin.configure(state="normal" if file_ok else "disabled")
        self.data_start_spin.configure(state="normal" if file_ok else "disabled")

        # 分析按钮：IDLE / ANALYZED 可用
        can_analyze = s in (STATE_IDLE, STATE_ANALYZED) and self.a_path_var.get().strip() and self.b_path_var.get().strip()
        self.analyze_btn.configure(state="normal" if can_analyze else "disabled")

        # 确认按钮：ANALYZED / CONFIRMED 可用
        can_confirm = s in (STATE_ANALYZED, STATE_CONFIRMED)
        self.confirm_btn.configure(state="normal" if can_confirm else "disabled")

        # 主键下拉
        key_ok = s in (STATE_ANALYZED, STATE_CONFIRMED) and not self._is_busy()
        self.a_key_combo.configure(state="readonly" if key_ok else "disabled")
        self.b_key_combo.configure(state="readonly" if key_ok else "disabled")

        # 选择面板
        sel_ok = s in (STATE_LOADED, STATE_EXPORTED) and not self._is_busy()
        for w in (self.search_entry, self.search_clear_btn, self.show_selected_cb,
                  self.select_all_btn, self.select_visible_btn, self.unselect_visible_btn,
                  self.clear_all_btn, self.no_text, self.paste_add_btn):
            w.configure(state="normal" if sel_ok else "disabled")

        # 映射面板
        self.reset_mapping_btn.configure(state="normal" if sel_ok else "disabled")

        # 导出
        can_export = s in (STATE_LOADED, STATE_EXPORTED) and self.selected_keys and not self._is_busy()
        can_preview = s in (STATE_LOADED, STATE_EXPORTED) and self.selected_keys and not self._is_busy()
        self.preview_btn.configure(state="normal" if can_preview else "disabled")
        self.export_btn.configure(state="normal" if can_export else "disabled")
        self.output_entry.configure(state="normal" if not self._is_busy() else "disabled")
        self.output_browse_btn.configure(state="normal" if not self._is_busy() else "disabled")

        # 步骤提示
        steps = {
            STATE_IDLE: '步骤1: 请选择源数据文件和目标模板文件，然后点击「分析表结构」',
            STATE_ANALYZED: '步骤2: 请确认主键字段，然后点击「确认并加载数据」',
            STATE_CONFIRMED: '步骤2: 主键已确认，请点击「确认并加载数据」加载数据',
            STATE_LOADED: '步骤3: 选择单号、检查字段映射，然后导出',
            STATE_EXPORTING: '正在导出，请稍候…',
            STATE_EXPORTED: '导出完成。可继续选择单号再次导出，或修改配置重新加载。',
        }
        self.step_var.set(steps.get(s, ""))

    # ════════════════════════════════════════════════════════
    #  文件选择
    # ════════════════════════════════════════════════════════

    def _browse_a(self):
        path = filedialog.askopenfilename(
            title="选择原始数据表格",
            filetypes=[("Excel 工作簿", "*.xlsx *.xlsm")],
        )
        if not path:
            return
        self.a_path_var.set(path)
        self._load_sheet_combo(path, self.a_sheet_combo, self.a_sheet_var)

    def _browse_b(self):
        path = filedialog.askopenfilename(
            title="选择目标格式表格",
            filetypes=[("Excel 工作簿", "*.xlsx *.xlsm")],
        )
        if not path:
            return
        self.b_path_var.set(path)
        self._load_sheet_combo(path, self.b_sheet_combo, self.b_sheet_var)
        self._suggest_output_path()

    def _on_a_path_change(self):
        self.a_sheet_combo["values"] = ()
        self.a_sheet_var.set("")
        self._invalidate(STATE_IDLE)

    def _on_b_path_change(self):
        self.b_sheet_combo["values"] = ()
        self.b_sheet_var.set("")
        self._invalidate(STATE_IDLE)

    def _commit_path(self, side: str):
        """支持用户直接粘贴文件路径后加载工作表列表。"""
        if self._is_busy():
            return "break"
        if side == "a":
            path, combo, variable = (
                self.a_path_var.get().strip(), self.a_sheet_combo, self.a_sheet_var
            )
        else:
            path, combo, variable = (
                self.b_path_var.get().strip(), self.b_sheet_combo, self.b_sheet_var
            )
        if path and Path(path).is_file():
            self._load_sheet_combo(path, combo, variable)
            if side == "b":
                self._suggest_output_path()
        return "break"

    def _on_data_start_change(self):
        self.export_summary = None
        if hasattr(self, "preview_btn"):
            self._update_controls()

    def _load_sheet_combo(self, path, combo, variable):
        try:
            names = get_sheet_names(path)
            combo["values"] = names
            if names:
                variable.set(names[0])
            self.log_var.set("工作表列表已就绪。")
        except Exception as exc:
            self.log_var.set(str(exc))

    def _suggest_output_path(self):
        b_path = self.b_path_var.get().strip()
        if not b_path:
            return
        p = Path(b_path)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        suffix = ".xlsm" if p.suffix.lower() == ".xlsm" else ".xlsx"
        suggested = p.with_name(f"{p.stem}_已填充_{timestamp}{suffix}")
        self.output_path_var.set(str(suggested))

    def _browse_output(self):
        b_path = self.b_path_var.get().strip() or "target.xlsx"
        p = Path(b_path)
        default_ext = ".xlsm" if p.suffix.lower() == ".xlsm" else ".xlsx"
        path = filedialog.asksaveasfilename(
            title="另存输出文件",
            defaultextension=default_ext,
            initialfile=Path(self.output_path_var.get()).name
            if self.output_path_var.get()
            else f"{p.stem}_已填充{default_ext}",
            filetypes=[
                ("Excel 工作簿", "*.xlsx"),
                ("含宏 Excel 工作簿", "*.xlsm"),
            ],
        )
        if path:
            self.output_path_var.set(path)

    # ════════════════════════════════════════════════════════
    #  分析表结构（步骤1）
    # ════════════════════════════════════════════════════════

    def _analyze_structure(self):
        try:
            a_path = self.a_path_var.get().strip()
            b_path = self.b_path_var.get().strip()
            a_sheet = self.a_sheet_var.get().strip()
            b_sheet = self.b_sheet_var.get().strip()
            if not a_path or not b_path:
                raise ExcelExporterError("请先选择源数据和目标模板文件。")
            if not a_sheet or not b_sheet:
                raise ExcelExporterError("请选择工作表。")

            a_header_row = int(self.a_header_row_var.get())
            b_header_row = int(self.b_header_row_var.get())

            a_headers = read_headers(a_path, a_sheet, a_header_row)
            b_headers = read_headers(b_path, b_sheet, b_header_row, data_only=False)

            self.a_headers = a_headers.headers
            self.b_headers = b_headers.headers
            self._a_field_options = list(a_headers.headers)
            self._b_field_options = list(b_headers.headers)

            # 填充主键下拉
            self.a_key_combo["values"] = self.a_headers
            self.b_key_combo["values"] = self.b_headers
            self._choose_default_key(self.a_key_var, self.a_headers)
            self._choose_default_key(self.b_key_var, self.b_headers)

            # 记录读取放到「确认并加载数据」步骤；这里只展示表头统计，
            # 避免解析大文件时界面卡死。
            self.a_info_var.set(
                f"共 {len(self.a_headers)} 个字段，点击「确认并加载数据」读取全部记录。"
            )

            # 目标统计
            try:
                b_wb_rows = 0
                from openpyxl import load_workbook
                wb_tmp = load_workbook(b_path, data_only=True, read_only=True)
                ws_tmp = wb_tmp[b_sheet]
                b_wb_rows = ws_tmp.max_row
                wb_tmp.close()
                self.b_info_var.set(
                    f"共 {b_wb_rows} 行，{len(self.b_headers)} 个字段"
                    f"（表头行 {b_header_row}）"
                )
            except Exception:
                self.b_info_var.set(f"共 {len(self.b_headers)} 个字段")

            if int(self.data_start_row_var.get()) <= b_header_row:
                self.data_start_row_var.set(b_header_row + 1)

            self.log_var.set(
                f"表结构已分析：源 {len(self.a_headers)} 字段，目标 {len(self.b_headers)} 字段。"
                f'请确认主键字段后点击「确认并加载数据」。'
            )
            self._set_state(STATE_ANALYZED)

        except Exception as exc:
            self.a_headers.clear()
            self.b_headers.clear()
            self._a_field_options.clear()
            self._b_field_options.clear()
            messagebox.showerror("分析失败", str(exc))
            self.log_var.set(f"分析失败：{exc}")
            self._set_state(STATE_IDLE)

    @staticmethod
    def _choose_default_key(variable, headers):
        current = variable.get()
        if current and current in headers:
            return
        normalized_keywords = {
            normalize_header(x)
            for x in ["no", "编号", "主键编号", "id", "单号", "订单号", "单",
                      "c4单据编号", "oa支付单编码", "编码"]
        }
        for header in headers:
            norm = normalize_header(header)
            if norm in normalized_keywords:
                variable.set(header)
                return
            if any(k in norm for k in ("单据", "单号", "编号", "编码", "no")):
                variable.set(header)
                return
        if headers:
            variable.set(headers[0])

    # ════════════════════════════════════════════════════════
    #  确认并加载数据（步骤2）
    # ════════════════════════════════════════════════════════

    def _confirm_and_load(self):
        if self._state not in (STATE_ANALYZED, STATE_CONFIRMED):
            return
        # ── 主线程：参数校验（不读取记录，避免卡顿） ──
        try:
            a_path = self.a_path_var.get().strip()
            b_path = self.b_path_var.get().strip()
            a_sheet = self.a_sheet_var.get().strip()
            b_sheet = self.b_sheet_var.get().strip()
            a_header_row = int(self.a_header_row_var.get())
            b_header_row = int(self.b_header_row_var.get())
            a_key = self.a_key_var.get().strip()
            b_key = self.b_key_var.get().strip()

            if not a_key or not b_key:
                raise ExcelExporterError("请先选择源和目标的主键字段。")
            if not a_key in self.a_headers:
                raise ExcelExporterError(f"源表中不存在主键字段：{a_key}")
            if not b_key in self.b_headers:
                raise ExcelExporterError(f"目标表中不存在主键字段：{b_key}")
        except Exception as exc:
            messagebox.showerror("加载失败", str(exc))
            return

        # ── 切换到解析状态，禁用交互并启动进度条 ──
        self._set_state(STATE_PARSING)
        self.progress_bar.configure(mode="determinate", maximum=100, value=0)
        self.log_var.set("正在解析源数据… 0%")

        self._load_thread = threading.Thread(
            target=self._load_worker,
            args=(a_path, a_sheet, a_header_row, a_key,
                  b_path, b_sheet, b_header_row, b_key),
            daemon=False,
        )
        self._load_thread.start()
        self.after(80, self._poll_progress)

    def _load_worker(self, a_path, a_sheet, a_header_row, a_key,
                     b_path, b_sheet, b_header_row, b_key):
        try:
            header_set, records, key_groups = read_records(
                a_path, a_sheet, a_header_row, a_key,
                allow_duplicates=True, progress_callback=self._push_load_progress,
            )
            self._progress_q.put(
                ("load_done", header_set, records, key_groups,
                 a_key, b_key, b_path, b_sheet, b_header_row)
            )
        except Exception as exc:
            self._progress_q.put(("error", exc, traceback.format_exc()))

    def _push_load_progress(self, cur, total):
        self._progress_q.put(("progress", cur, total))

    def _poll_progress(self):
        """仅由 Tk 主线程消费后台解析结果。"""
        if self._state != STATE_PARSING:
            return
        try:
            msg = self._progress_q.get_nowait()
        except queue.Empty:
            self.after(80, self._poll_progress)
            return

        if msg[0] == "progress":
            self._update_progress(msg[1], msg[2], "正在解析源数据…")
            self.after(80, self._poll_progress)
            return
        if msg[0] == "load_done":
            try:
                self._finish_load(*msg[1:])
            except Exception as exc:
                self._fail_load(exc, traceback.format_exc())
            return
        if msg[0] == "error":
            self._fail_load(msg[1], msg[2])
            return

    def _finish_load(self, header_set, records, key_groups,
                     a_key, b_key, b_path, b_sheet, b_header_row):
        self.a_records = records
        self.key_groups = key_groups
        self.a_headers = header_set.headers
        self._a_field_options = list(header_set.headers)

        self.selected_keys.clear()
        self.field_mapping = build_auto_mapping(
            self.a_headers, self.b_headers, a_key, b_key
        )

        self.progress_bar.configure(mode="determinate")
        self.progress_bar["value"] = self.progress_bar["maximum"]
        self.log_var.set("源数据解析完成，正在刷新列表…")

        self._set_state(STATE_LOADED)
        self._refresh_tree()
        self._rebuild_mapping_ui()
        self._suggest_output_path()

        dupes = sum(1 for rows in key_groups.values() if len(rows) > 1)
        self.log_var.set(
            f"加载完成：{len(key_groups)} 个唯一编号，{len(records)} 行数据。"
            + (f" {dupes} 组编号有重复行。" if dupes else "")
        )

    def _fail_load(self, exc, details):
        self.progress_bar.configure(mode="determinate", value=0)
        self.a_records.clear()
        self.key_groups.clear()
        self.selected_keys.clear()
        self.field_mapping.clear()
        self._refresh_tree()
        self._rebuild_mapping_ui()
        self.log_var.set(f"加载失败：{exc}")
        self._set_state(STATE_ANALYZED)
        messagebox.showerror("加载失败", f"{exc}\n\n{details[:500]}")

    def _update_progress(self, cur, total, label="正在处理…"):
        if total and total > 0:
            self.progress_bar.configure(mode="determinate", maximum=total)
            self.progress_bar["value"] = cur
            pct = cur * 100 // total
            self.log_var.set(f"{label} {cur}/{total}（{pct}%）")
        else:
            self.progress_bar.configure(mode="determinate", maximum=100, value=0)

    # ════════════════════════════════════════════════════════
    #  单号选择树
    # ════════════════════════════════════════════════════════

    def _refresh_tree(self):
        if not hasattr(self, "no_tree"):
            return
        query = normalize_text(self.search_var.get()).lower()
        show_only_selected = self.show_selected_var.get()

        for item in self.no_tree.get_children():
            self.no_tree.delete(item)

        visible_unique = 0
        for key, records_list in self.key_groups.items():
            if query and query not in key.lower():
                if not (show_only_selected and key in self.selected_keys):
                    continue
            if show_only_selected and key not in self.selected_keys:
                continue
            visible_unique += 1
            mark = "☑" if key in self.selected_keys else "☐"
            row_indices = ",".join(str(r.row_index) for r in records_list)
            self.no_tree.insert(
                "", "end", iid=key,
                values=(mark, key, len(records_list), row_indices)
            )

        total_selected = len(self.selected_keys)
        total_rows = sum(
            len(self.key_groups.get(k, [])) for k in self.selected_keys
        )
        self.count_var.set(
            f"已选 {total_selected} 个编号（{total_rows} 行明细）  "
            f"|  显示 {visible_unique} 个编号"
        )

    def _on_tree_click(self, event):
        if self._state not in (STATE_LOADED, STATE_EXPORTED):
            return
        if self.no_tree.identify_column(event.x) != "#1":
            return
        item = self.no_tree.identify_row(event.y)
        if not item:
            return
        self._toggle_key(item)

    def _on_tree_double_click(self, event):
        if self._state not in (STATE_LOADED, STATE_EXPORTED):
            return
        if self.no_tree.identify_column(event.x) == "#1":
            return
        item = self.no_tree.identify_row(event.y)
        if not item:
            return
        self._toggle_key(item)

    def _toggle_tree_item(self, event=None):
        if self._state not in (STATE_LOADED, STATE_EXPORTED):
            return "break"
        item = self.no_tree.identify_row(event.y) if event is not None else ""
        if not item:
            item = self.no_tree.focus()
        if not item:
            return "break"
        self._toggle_key(item)
        return "break"

    def _toggle_key(self, key):
        if key in self.selected_keys:
            self.selected_keys.discard(key)
            self.no_tree.set(key, column="selected", value="☐")
        else:
            self.selected_keys.add(key)
            self.no_tree.set(key, column="selected", value="☑")
        self._update_count_display()
        self._update_controls()

    def _visible_keys(self):
        return list(self.no_tree.get_children())

    def _update_count_display(self):
        total_selected = len(self.selected_keys)
        total_rows = sum(len(self.key_groups.get(k, [])) for k in self.selected_keys)
        self.count_var.set(
            f"已选 {total_selected} 个编号（{total_rows} 行明细）  "
            f"|  显示 {len(self._visible_keys())} 个编号"
        )

    def _on_search_change(self):
        if self._search_after_id is not None:
            self.after_cancel(self._search_after_id)
        self._search_after_id = self.after(300, self._refresh_tree)

    def _clear_search(self):
        self.search_var.set("")

    def _select_all(self):
        self.selected_keys.update(self.key_groups.keys())
        self._refresh_tree()
        self._update_controls()

    def _select_visible(self):
        self.selected_keys.update(self._visible_keys())
        self._refresh_tree()
        self._update_controls()

    def _unselect_visible(self):
        self.selected_keys.difference_update(self._visible_keys())
        self._refresh_tree()
        self._update_controls()

    def _clear_selection(self):
        self.selected_keys.clear()
        self._refresh_tree()
        self._update_controls()

    def _select_from_paste(self):
        if self._state not in (STATE_LOADED, STATE_EXPORTED):
            return

        raw = self.no_text.get("1.0", "end").strip()
        tokens = [
            unicodedata.normalize("NFKC", token).strip()
            for token in re.split(r"[,，;；\s]+", raw)
            if token.strip()
        ]
        if not tokens:
            self.log_var.set("粘贴框中没有可识别的单号。")
            return

        available = set(self.key_groups.keys())
        matched = [t for t in tokens if t in available]
        missing = list(dict.fromkeys(t for t in tokens if t not in available))

        new_count = 0
        for t in matched:
            if t not in self.selected_keys:
                self.selected_keys.add(t)
                new_count += 1

        self.no_text.delete("1.0", "end")
        self._refresh_tree()
        self._update_controls()

        parts = [f"追加选择 {new_count} 个新编号（共 {len(matched)} 个匹配）"]
        if missing:
            preview = "、".join(missing[:8])
            suffix = "…" if len(missing) > 8 else ""
            parts.append(f"；{len(missing)} 个未找到：{preview}{suffix}")
        self.log_var.set("".join(parts))

    # ════════════════════════════════════════════════════════
    #  字段映射（可编辑）— 步骤3
    # ════════════════════════════════════════════════════════

    def _rebuild_mapping_ui(self):
        for item in self.map_tree.get_children():
            self.map_tree.delete(item)
        if not self.field_mapping:
            return

        source_options = ["（留空）"] + self._a_field_options
        matched_count = 0
        total = len(self.field_mapping)

        for b_header, a_header in self.field_mapping.items():
            if a_header is not None:
                matched_count += 1
                match_type = "主键" if a_header == self.a_key_var.get().strip() else "同义词"
            else:
                match_type = "未匹配"
            self.map_tree.insert(
                "", "end", iid=b_header,
                values=(b_header, a_header or "（留空）", match_type),
                tags=("unmatch",) if a_header is None else ()
            )
        self.map_tree.tag_configure("unmatch", foreground="red")

        self.map_count_var.set(
            f"已匹配 {matched_count}/{total} 字段  |  双击行可调整来源"
        )

    def _on_map_double_click(self, event):
        if self._state not in (STATE_LOADED, STATE_EXPORTED):
            return
        item = self.map_tree.identify_row(event.y)
        if not item:
            return
        b_header = item

        # 主键强制映射，不可编辑
        b_key = self.b_key_var.get().strip()
        if b_header == b_key:
            messagebox.showinfo("提示", f"主键字段“{b_header}”强制对应源表主键，不可修改。")
            return

        current = self.field_mapping.get(b_header, None)
        source_options = ["（留空）"] + self._a_field_options
        dialog = MappingDialog(self, b_header, current, source_options)
        self.wait_window(dialog)
        if dialog.result is not None:
            self.field_mapping[b_header] = dialog.result if dialog.result != "（留空）" else None
            self._rebuild_mapping_ui()

    def _reset_mapping(self):
        if self._state not in (STATE_LOADED, STATE_EXPORTED):
            return
        self.field_mapping = build_auto_mapping(
            self.a_headers, self.b_headers,
            self.a_key_var.get().strip(),
            self.b_key_var.get().strip(),
        )
        self._rebuild_mapping_ui()
        self.log_var.set("字段映射已恢复为自动匹配。")

    # ════════════════════════════════════════════════════════
    #  导出预检查（步骤4）
    # ════════════════════════════════════════════════════════

    def _preview_export(self):
        if self._state not in (STATE_LOADED, STATE_EXPORTED) or not self.selected_keys:
            return
        try:
            summary = build_export_summary(
                a_path=self.a_path_var.get().strip(),
                a_sheet=self.a_sheet_var.get().strip(),
                a_header_row=int(self.a_header_row_var.get()),
                a_key_header=self.a_key_var.get().strip(),
                b_path=self.b_path_var.get().strip(),
                b_sheet=self.b_sheet_var.get().strip(),
                b_header_row=int(self.b_header_row_var.get()),
                b_key_header=self.b_key_var.get().strip(),
                data_start_row=int(self.data_start_row_var.get()),
                selected_keys=self.selected_keys,
                field_mapping=self.field_mapping,
                output_path=self.output_path_var.get().strip() or "（未设置）",
                key_groups=self.key_groups,
            )
            self.export_summary = summary

            lines = [
                f"选中唯一编号：{summary.selected_key_count} 个",
                f"对应源数据明细：{summary.total_source_rows} 行",
                f"目标表已有数据：{summary.target_existing_rows} 行",
            ]
            if summary.target_duplicate_keys:
                lines.append(
                    f"目标表已存在编号：{len(summary.target_duplicate_keys)} 个，将跳过"
                )
                preview_keys = summary.target_duplicate_keys[:8]
                lines.append("  " + "、".join(preview_keys)
                             + ("…" if len(summary.target_duplicate_keys) > 8 else ""))
            lines.append(f"实际新增：{summary.actual_row_count} 行")
            lines.append(
                f"写入位置：第 {summary.insertion_start_row} ~ "
                f"{summary.insertion_end_row} 行"
            )
            lines.append(f"字段映射：{summary.mapping_matched}/{summary.mapping_total}")
            lines.append(f"输出文件：{summary.output_path}")

            messagebox.showinfo("导出预检查", "\n".join(lines))
            self.log_var.set('预检查完成。请确认后点击「确认导出」。')
        except Exception as exc:
            messagebox.showerror("预检查失败", str(exc))
            self.log_var.set(f"预检查失败：{exc}")

    # ════════════════════════════════════════════════════════
    #  执行导出
    # ════════════════════════════════════════════════════════

    def _start_export(self):
        if self._state not in (STATE_LOADED, STATE_EXPORTED) or not self.selected_keys:
            return

        output_path = self.output_path_var.get().strip()
        if not output_path:
            messagebox.showwarning("缺少路径", "请先设置输出文件路径。")
            return

        # 先在主线程完成校验，再进入 busy 状态
        try:
            a_path = self.a_path_var.get().strip()
            b_path = self.b_path_var.get().strip()
            a_sheet = self.a_sheet_var.get().strip()
            b_sheet = self.b_sheet_var.get().strip()
            a_header_row = int(self.a_header_row_var.get())
            b_header_row = int(self.b_header_row_var.get())
            data_start_row = int(self.data_start_row_var.get())
            a_key = self.a_key_var.get().strip()
            b_key = self.b_key_var.get().strip()

            # 检查输出文件是否已存在
            out_path = Path(output_path)
            overwrite = False
            if out_path.exists():
                if not messagebox.askyesno("文件已存在",
                    f"文件已存在：\n{output_path}\n\n是否覆盖？"):
                    return
                overwrite = True

            params = {
                "a_path": a_path,
                "a_sheet": a_sheet,
                "a_header_row": a_header_row,
                "a_key_header": a_key,
                "b_path": b_path,
                "b_sheet": b_sheet,
                "b_header_row": b_header_row,
                "b_key_header": b_key,
                "data_start_row": data_start_row,
                "selected_keys": tuple(self.selected_keys),
                "field_mapping": dict(self.field_mapping),
                "output_path": output_path,
                "key_groups": self.key_groups,
                "skip_target_dupes": True,
                "overwrite": overwrite,
            }
        except Exception as exc:
            messagebox.showerror("参数错误", str(exc))
            return

        self._set_state(STATE_EXPORTING)
        self.progress_bar.configure(mode="determinate", maximum=100, value=0)
        self.log_var.set("正在导出… 0%")

        self._export_thread = threading.Thread(
            target=self._export_worker, args=(params,), daemon=False
        )
        self._export_thread.start()
        self.after(100, self._poll_export_result)

    def _export_worker(self, params):
        def _progress(cur, total):
            self._export_results.put(("progress", cur, total))
        try:
            result = export_selected_records(**params, progress_callback=_progress)
            self._export_results.put(("success", result))
        except Exception as exc:
            details = traceback.format_exc()
            self._export_results.put(("failed", exc, details))

    def _poll_export_result(self):
        """仅由 Tk 主线程消费后台导出结果。"""
        if self._state != STATE_EXPORTING:
            return
        try:
            result = self._export_results.get_nowait()
        except queue.Empty:
            self.after(100, self._poll_export_result)
            return

        if result[0] == "progress":
            self._update_progress(result[1], result[2], "正在导出…")
            self.after(100, self._poll_export_result)
            return

        if result[0] == "success":
            self._export_success(result[1])
        else:
            self._export_failed(result[1], result[2])

    def _export_success(self, result):
        self.progress_bar.configure(mode="determinate")
        self.progress_bar["value"] = self.progress_bar["maximum"]
        msg = (
            f"导出完成：{result.exported_count} 条记录\n"
            f"写入目标表第 {result.first_output_row} ~ {result.last_output_row} 行"
        )
        if result.skipped_target_dupes > 0:
            msg += f"\n跳过目标表已存在：{result.skipped_target_dupes} 条"
        msg += f"\n\n文件位置：\n{result.output_path}"

        self.log_var.set(msg.replace("\n", "  |  "))
        self._set_state(STATE_EXPORTED)
        try:
            self._save_config()
        except Exception as exc:
            self.log_var.set(
                self.log_var.get() + f"  |  配置未保存：{exc}"
            )

        if messagebox.askyesno("导出完成", msg + "\n\n是否打开所在文件夹？"):
            os.startfile(str(Path(result.output_path).parent))

    def _export_failed(self, exc, details):
        self.progress_bar.configure(mode="determinate", value=0)
        self.log_var.set(f"导出失败：{exc}")
        self._set_state(STATE_LOADED)
        messagebox.showerror(
            "导出失败",
            f"{exc}\n\n详细信息：\n{details[:500]}"
        )

    # ════════════════════════════════════════════════════════
    #  配置持久化
    # ════════════════════════════════════════════════════════

    def _load_config(self):
        path = config_path()
        if not path.exists():
            return
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            self.a_path_var.set(data.get("a_path", ""))
            self.b_path_var.set(data.get("b_path", ""))
            self.a_header_row_var.set(data.get("a_header_row", 1))
            self.b_header_row_var.set(data.get("b_header_row", 1))
            self.data_start_row_var.set(data.get("data_start_row", 2))

            for file_path, combo, variable in (
                (self.a_path_var.get(), self.a_sheet_combo, self.a_sheet_var),
                (self.b_path_var.get(), self.b_sheet_combo, self.b_sheet_var),
            ):
                if file_path and Path(file_path).exists():
                    try:
                        names = get_sheet_names(file_path)
                        combo["values"] = names
                        saved = data.get(
                            "a_sheet" if combo is self.a_sheet_combo else "b_sheet", ""
                        )
                        variable.set(saved if saved in names else (names[0] if names else ""))
                    except Exception:
                        pass

            self._suggest_output_path()
            self.log_var.set('已恢复上次配置，请点击「分析表结构」。')
        except Exception:
            self.log_var.set("恢复配置失败，请重新选择文件。")

    def _save_config(self):
        path = config_path()
        path.parent.mkdir(parents=True, exist_ok=True)
        data = {
            "a_path": self.a_path_var.get().strip(),
            "b_path": self.b_path_var.get().strip(),
            "a_sheet": self.a_sheet_var.get().strip(),
            "b_sheet": self.b_sheet_var.get().strip(),
            "a_header_row": int(self.a_header_row_var.get()),
            "b_header_row": int(self.b_header_row_var.get()),
            "data_start_row": int(self.data_start_row_var.get()),
        }
        path.write_text(
            json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
        )

    def _on_close(self):
        if self._state in (STATE_PARSING, STATE_EXPORTING):
            messagebox.showwarning(
                "正在处理", "解析或导出正在进行中，请等待完成后再关闭窗口。"
            )
            return
        try:
            self._save_config()
        except Exception:
            pass
        self.destroy()


# ── 映射编辑弹窗 ──────────────────────────────────────────

class MappingDialog(tk.Toplevel):
    def __init__(self, parent, target_field: str, current: str | None,
                 source_options: list[str]):
        super().__init__(parent)
        self.title("调整字段映射")
        self.result = None
        self.geometry("400x150")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        ttk.Label(self, text=f'目标字段：{target_field}',
                  font=("", 11, "bold")).pack(pady=(12, 4))
        ttk.Label(self, text="数据来源：").pack()

        self._combo_var = tk.StringVar(value=current if current else "（留空）")
        combo = ttk.Combobox(
            self, textvariable=self._combo_var,
            values=source_options, state="readonly", width=30
        )
        combo.pack(pady=6)

        btn_frame = ttk.Frame(self)
        btn_frame.pack(pady=8)
        ttk.Button(btn_frame, text="确定", command=self._ok).pack(side="left", padx=6)
        ttk.Button(btn_frame, text="取消", command=self.destroy).pack(side="left", padx=6)

    def _ok(self):
        self.result = self._combo_var.get()
        self.destroy()


# ════════════════════════════════════════════════════════════

if __name__ == "__main__":
    app = ExcelNOExporterApp()
    app.mainloop()
