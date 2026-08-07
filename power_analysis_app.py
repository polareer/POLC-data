from __future__ import annotations

import argparse
import json
import queue
import sys
import threading
from datetime import timedelta
from pathlib import Path

import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from power_analysis_core import (
    cache_is_current,
    compare_products,
    get_device_time_range,
    list_batches,
    list_devices,
    list_process_rules,
    list_products,
    preprocess,
    resolve_sources,
)


APP_TITLE = "设备—产品功耗对比分析"
EXAMPLE_PRODUCTS = ["SLP846011KGV0025", "SLP846011KGV0050"]


def build_chinese_detail_export(detail: pd.DataFrame) -> pd.DataFrame:
    """Create the user-facing batch export with Chinese-only headers."""
    positions = detail["pos_list"].map(
        lambda value: "、".join(json.loads(value)) if isinstance(value, str) and value else ""
    )
    batch_type = detail.apply(
        lambda row: "单产品独占" if row["product_count"] == 1 else "混合批次分摊",
        axis=1,
    )
    return pd.DataFrame(
        {
            "批次编号": detail["batch_id"],
            "产品型号": detail["product"],
            "工序号": detail["process_ids"],
            "温度点": detail["temperature_points"],
            "开始时间": pd.to_datetime(detail["begin_ts"]).dt.strftime("%Y-%m-%d %H:%M:%S"),
            "结束时间": pd.to_datetime(detail["stop_ts"]).dt.strftime("%Y-%m-%d %H:%M:%S"),
            "测试时长(分钟)": detail["duration_hours"] * 60,
            "测试行数": detail["row_count"],
            "合格行数": detail["passed_rows"],
            "测试合格率": detail["pass_rate"],
            "测试工位数": detail["pos_count"],
            "测试工位列表": positions,
            "批次类型": batch_type,
            "产品分摊比例": detail["allocation_share"],
            "功率采样数": detail["sample_count"],
            "有效观测时长(h)": detail["observed_hours"],
            "覆盖率": detail["coverage_ratio"],
            "设备电表电量(kWh)": detail["meter_energy_kwh"],
            "功率积分电量(kWh)": detail["integrated_energy_kwh"],
            "设备平均功率(kW)": detail["avg_power_kw"],
            "峰值功率(kW)": detail["peak_power_kw"],
            "分摊电量(kWh)": detail["allocated_energy_kwh"],
            "分摊功率积分电量(kWh)": detail["allocated_integrated_kwh"],
            "分摊平均功率(kW)": detail["allocated_avg_power_kw"],
            "是否匹配功耗": detail["matched"].map({True: "是", False: "否"}),
        }
    )


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=APP_TITLE)
    parser.add_argument("--kanban", type=Path, help="产品工艺/设备记录 XLSX")
    parser.add_argument("--eip", type=Path, help="设备用电量 XLSX")
    parser.add_argument("--search-dir", type=Path, default=Path(__file__).resolve().parent.parent)
    parser.add_argument("--database", type=Path, default=Path(__file__).resolve().parent / "output" / "power_analysis_cache.sqlite")
    parser.add_argument("--preprocess-only", action="store_true")
    parser.add_argument("--ui-smoke-test", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--force", action="store_true", help="忽略缓存并重新预处理")
    return parser.parse_args()


class PowerAnalysisApp:
    def __init__(self, root: tk.Tk, kanban: Path, eip: Path, database: Path, force: bool = False):
        self.root = root
        self.kanban = kanban
        self.eip = eip
        self.database = database
        self.events: queue.Queue = queue.Queue()
        self.devices = pd.DataFrame()
        self.products = pd.DataFrame()
        self.process_rules = pd.DataFrame()
        self.process_ids: list[str | None] = [None]
        self.batches = pd.DataFrame()
        self.batch_ids: list[int | None] = [None]
        self.summary = pd.DataFrame()
        self.detail = pd.DataFrame()
        self.device_time_start = None
        self.device_time_end = None
        self.preprocessing = False
        self.optional_result_vars = {
            "批次": tk.BooleanVar(value=False),
            "覆盖率": tk.BooleanVar(value=False),
            "合格率": tk.BooleanVar(value=False),
            "批次类型": tk.BooleanVar(value=False),
        }

        root.title(APP_TITLE)
        root.geometry("1600x980")
        root.minsize(1180, 760)
        self._configure_style()
        self._build_layout()
        root.after(100, self._poll_events)

        if not force and cache_is_current(database, kanban, eip):
            self._load_cache()
        else:
            self._start_preprocess()

    def _configure_style(self) -> None:
        style = ttk.Style()
        if "vista" in style.theme_names():
            style.theme_use("vista")
        style.configure("Title.TLabel", font=("Microsoft YaHei UI", 18, "bold"))
        style.configure("Subtitle.TLabel", font=("Microsoft YaHei UI", 10), foreground="#475569")
        style.configure("Section.TLabelframe.Label", font=("Microsoft YaHei UI", 11, "bold"))
        style.configure("Treeview", rowheight=26, font=("Microsoft YaHei UI", 9))
        style.configure("Treeview.Heading", font=("Microsoft YaHei UI", 9, "bold"))

    def _build_layout(self) -> None:
        outer = ttk.Frame(self.root, padding=14)
        outer.pack(fill="both", expand=True)

        ttk.Label(outer, text=APP_TITLE, style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            outer,
            text="按完整时间戳将产品测试批次与设备功率采样关联；支持同设备多产品对比与结果导出。",
            style="Subtitle.TLabel",
        ).pack(anchor="w", pady=(2, 10))

        source = ttk.LabelFrame(outer, text="数据源与预处理", style="Section.TLabelframe", padding=8)
        source.pack(fill="x")
        source.columnconfigure(1, weight=1)
        ttk.Label(source, text="产品工艺表").grid(row=0, column=0, sticky="w", padx=(0, 8))
        self.kanban_var = tk.StringVar(value=str(self.kanban))
        ttk.Entry(source, textvariable=self.kanban_var, state="readonly").grid(row=0, column=1, sticky="ew")
        self.choose_kanban_button = ttk.Button(source, text="选择", command=self._choose_kanban)
        self.choose_kanban_button.grid(row=0, column=2, padx=6)
        ttk.Label(source, text="设备用电表").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=(6, 0))
        self.eip_var = tk.StringVar(value=str(self.eip))
        ttk.Entry(source, textvariable=self.eip_var, state="readonly").grid(row=1, column=1, sticky="ew", pady=(6, 0))
        self.choose_eip_button = ttk.Button(source, text="选择", command=self._choose_eip)
        self.choose_eip_button.grid(row=1, column=2, padx=6, pady=(6, 0))
        self.preprocess_button = ttk.Button(source, text="重新预处理", command=self._start_preprocess)
        self.preprocess_button.grid(row=0, column=3, rowspan=2, padx=(8, 0), sticky="ns")

        controls = ttk.LabelFrame(outer, text="分析条件", style="Section.TLabelframe", padding=8)
        controls.pack(fill="x", pady=(10, 8))
        controls.columnconfigure(1, weight=1)
        controls.columnconfigure(3, weight=1)
        ttk.Label(controls, text="设备").grid(row=0, column=0, sticky="w")
        self.device_var = tk.StringVar()
        self.device_combo = ttk.Combobox(controls, textvariable=self.device_var, state="readonly", width=42)
        self.device_combo.grid(row=0, column=1, sticky="ew", padx=(6, 16))
        self.device_combo.bind("<<ComboboxSelected>>", lambda _: self._load_products())
        ttk.Label(controls, text="产品型号（Ctrl/Shift 多选）").grid(row=0, column=2, sticky="nw")
        self.product_list = tk.Listbox(controls, selectmode="extended", exportselection=False, height=5, font=("Consolas", 10))
        self.product_list.grid(row=0, column=3, rowspan=9, sticky="nsew", padx=(6, 12))
        scroll = ttk.Scrollbar(controls, orient="vertical", command=self.product_list.yview)
        scroll.grid(row=0, column=4, rowspan=9, sticky="ns")
        self.product_list.configure(yscrollcommand=scroll.set)
        self.product_list.bind("<<ListboxSelect>>", lambda _: self._load_process_rules())

        ttk.Label(controls, text="开始时间").grid(row=1, column=0, sticky="w", pady=(6, 0))
        self.start_var = tk.StringVar()
        ttk.Entry(controls, textvariable=self.start_var, width=22).grid(row=1, column=1, sticky="w", padx=(6, 0), pady=(6, 0))
        ttk.Label(controls, text="结束时间").grid(row=2, column=0, sticky="w", pady=(6, 0))
        self.end_var = tk.StringVar()
        ttk.Entry(controls, textvariable=self.end_var, width=22).grid(row=2, column=1, sticky="w", padx=(6, 0), pady=(6, 0))
        quick_range = ttk.Frame(controls)
        quick_range.grid(row=3, column=0, columnspan=2, sticky="w", pady=(5, 0))
        ttk.Label(quick_range, text="快捷范围：").pack(side="left")
        ttk.Button(quick_range, text="全部", width=6, command=lambda: self._set_time_range()).pack(side="left", padx=(0, 4))
        ttk.Button(quick_range, text="最近7天", width=8, command=lambda: self._set_time_range(7)).pack(side="left", padx=(0, 4))
        ttk.Button(quick_range, text="最近30天", width=8, command=lambda: self._set_time_range(30)).pack(side="left")
        ttk.Label(
            controls,
            text="格式 YYYY-MM-DD 或 YYYY-MM-DD HH:MM:SS；筛选与该时段有交集的批次",
            style="Subtitle.TLabel",
        ).grid(row=8, column=0, columnspan=2, sticky="w", pady=(3, 0))

        ttk.Label(controls, text="最短测试时长(分钟)").grid(row=4, column=0, sticky="w", pady=(6, 0))
        self.min_duration_var = tk.StringVar(value="120")
        ttk.Entry(controls, textvariable=self.min_duration_var, width=12).grid(row=4, column=1, sticky="w", padx=(6, 0), pady=(6, 0))

        ttk.Label(controls, text="PROCESSID工序").grid(row=5, column=0, sticky="w", pady=(6, 0))
        self.process_var = tk.StringVar(value="自动（全部配置工序）")
        self.process_combo = ttk.Combobox(controls, textvariable=self.process_var, state="readonly")
        self.process_combo.grid(row=5, column=1, sticky="ew", padx=(6, 16), pady=(6, 0))
        self.process_combo["values"] = ["自动（全部配置工序）"]
        self.process_combo.current(0)
        self.process_combo.bind("<<ComboboxSelected>>", lambda _: self._clear_batches())

        ttk.Label(controls, text="具体批次").grid(row=6, column=0, sticky="w", pady=(6, 0))
        batch_frame = ttk.Frame(controls)
        batch_frame.grid(row=6, column=1, sticky="ew", padx=(6, 16), pady=(6, 0))
        batch_frame.columnconfigure(0, weight=1)
        self.batch_var = tk.StringVar(value="全部符合条件的批次")
        self.batch_combo = ttk.Combobox(batch_frame, textvariable=self.batch_var, state="readonly")
        self.batch_combo.grid(row=0, column=0, sticky="ew")
        self.batch_combo["values"] = ["全部符合条件的批次"]
        self.batch_combo.current(0)
        ttk.Button(batch_frame, text="更新批次", command=self._refresh_batches).grid(row=0, column=1, padx=(6, 0))

        self.exclusive_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            controls,
            text="仅使用单产品独占批次（推荐，避免混合测试无法区分功耗）",
            variable=self.exclusive_var,
        ).grid(row=7, column=2, columnspan=2, sticky="w", pady=(5, 0))
        action = ttk.Frame(controls)
        action.grid(row=0, column=5, rowspan=9, sticky="ns")
        self.analyze_button = ttk.Button(action, text="开始对比", command=self._analyze, state="disabled")
        self.analyze_button.pack(fill="x", pady=(0, 8))
        self.export_button = ttk.Button(action, text="导出结果", command=self._export, state="disabled")
        self.export_button.pack(fill="x")
        ttk.Button(action, text="结果列设置", command=self._show_result_column_settings).pack(fill="x", pady=(8, 0))

        summary_frame = ttk.LabelFrame(outer, text="产品对比汇总", style="Section.TLabelframe", padding=6)
        summary_frame.pack(fill="x")
        summary_columns = [
            "产品型号", "工序号", "温度点", "测试批次", "功耗匹配批次", "独占批次", "混合批次", "测试时长(min)", "测试合格率", "测试工位数",
            "有效观测(h)", "分摊电量(kWh)", "批均电量(kWh)", "设备平均功率(kW)", "峰值功率(kW)", "平均覆盖率",
        ]
        self.summary_tree = ttk.Treeview(summary_frame, columns=summary_columns, show="headings", height=4)
        for column in summary_columns:
            self.summary_tree.heading(column, text=column)
            width = 165 if column == "产品型号" else 92
            if column == "工序号":
                width = 105
            if column == "温度点":
                width = 185
            if column == "测试时长(min)":
                width = 112
            self.summary_tree.column(column, width=width, anchor="w" if column in {"产品型号", "工序号", "温度点"} else "e")
        self.summary_tree.pack(fill="x")

        notebook = ttk.Notebook(outer)
        notebook.pack(fill="both", expand=True, pady=(8, 4))
        chart_tab = ttk.Frame(notebook)
        detail_tab = ttk.Frame(notebook)
        notebook.add(chart_tab, text="对比图")
        notebook.add(detail_tab, text="批次功耗明细")

        self.chart_canvas = tk.Canvas(chart_tab, background="#FFFFFF", highlightthickness=0)
        self.chart_canvas.pack(fill="both", expand=True)
        self.chart_canvas.bind("<Configure>", lambda _: self._draw_charts())

        detail_columns = [
            "批次", "产品型号", "工序号", "温度点", "开始时间", "结束时间", "测试时长(min)", "测试合格率", "测试工位数",
            "批次类型", "采样数", "覆盖率", "分摊电量(kWh)", "设备均功率(kW)", "峰值功率(kW)",
        ]
        self.detail_tree = ttk.Treeview(detail_tab, columns=detail_columns, show="headings")
        for column in detail_columns:
            self.detail_tree.heading(column, text=column)
            self.detail_tree.column(
                column,
                width=185 if column == "温度点" else (165 if "时间" in column or column == "产品型号" else 105),
                anchor="w" if column in {"产品型号", "工序号", "温度点"} else "e",
            )
        xscroll = ttk.Scrollbar(detail_tab, orient="horizontal", command=self.detail_tree.xview)
        yscroll = ttk.Scrollbar(detail_tab, orient="vertical", command=self.detail_tree.yview)
        self.detail_tree.configure(xscrollcommand=xscroll.set, yscrollcommand=yscroll.set)
        self.detail_tree.grid(row=0, column=0, sticky="nsew")
        yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.grid(row=1, column=0, sticky="ew")
        detail_tab.rowconfigure(0, weight=1)
        detail_tab.columnconfigure(0, weight=1)

        self.summary_optional_columns = {
            "批次": {"测试批次", "功耗匹配批次"},
            "覆盖率": {"平均覆盖率"},
            "合格率": {"测试合格率"},
            "批次类型": {"独占批次", "混合批次"},
        }
        self.detail_optional_columns = {
            "批次": {"批次"},
            "覆盖率": {"覆盖率"},
            "合格率": {"测试合格率"},
            "批次类型": {"批次类型"},
        }
        self._apply_result_columns()

        self.status_var = tk.StringVar(value="准备中")
        ttk.Label(outer, textvariable=self.status_var, style="Subtitle.TLabel").pack(fill="x", pady=(2, 0))

    def _choose_kanban(self) -> None:
        value = filedialog.askopenfilename(title="选择产品工艺表", filetypes=[("Excel", "*.xlsx")])
        if value:
            self.kanban = Path(value)
            self.kanban_var.set(value)
            self._source_changed()

    def _choose_eip(self) -> None:
        value = filedialog.askopenfilename(title="选择设备用电表", filetypes=[("Excel", "*.xlsx")])
        if value:
            self.eip = Path(value)
            self.eip_var.set(value)
            self._source_changed()

    def _source_changed(self) -> None:
        self.analyze_button.configure(state="disabled")
        self.export_button.configure(state="disabled")
        self._clear_batches()
        self.status_var.set("数据源已更换；请确认两张表后点击“重新预处理”。")

    def _start_preprocess(self) -> None:
        if self.preprocessing:
            self.status_var.set("预处理正在进行，请等待完成后再操作。")
            return
        self.preprocessing = True
        self.preprocess_button.configure(state="disabled")
        self.choose_kanban_button.configure(state="disabled")
        self.choose_eip_button.configure(state="disabled")
        self.analyze_button.configure(state="disabled")
        self.export_button.configure(state="disabled")
        self.status_var.set("开始预处理，请稍候……")
        kanban = self.kanban
        eip = self.eip

        def worker() -> None:
            try:
                summary = preprocess(kanban, eip, self.database, lambda text: self.events.put(("progress", text)))
                self.events.put(("ready", summary))
            except Exception as exc:
                self.events.put(("error", str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    def _poll_events(self) -> None:
        try:
            while True:
                kind, payload = self.events.get_nowait()
                if kind == "progress":
                    self.status_var.set(payload)
                elif kind == "ready":
                    self.preprocessing = False
                    kanban_profile = payload["kanban_profile"]
                    self.status_var.set(
                        f"预处理完成：工艺表采用 {kanban_profile['rows']:,} 行、跳过隐藏 {kanban_profile.get('hidden_rows_skipped', 0):,} 行；"
                        f"Sheet4 导入 {kanban_profile.get('process_config_rows', 0):,} 条型号工序规则；"
                        f"{payload['batch_count']:,} 个测试批次，{payload['link_profile']['matched_batches']:,} 个批次匹配到功耗"
                    )
                    self.preprocess_button.configure(state="normal")
                    self.choose_kanban_button.configure(state="normal")
                    self.choose_eip_button.configure(state="normal")
                    self._load_cache()
                elif kind == "error":
                    self.preprocessing = False
                    self.preprocess_button.configure(state="normal")
                    self.choose_kanban_button.configure(state="normal")
                    self.choose_eip_button.configure(state="normal")
                    self.status_var.set("预处理失败")
                    messagebox.showerror("预处理失败", payload)
        except queue.Empty:
            pass
        self.root.after(150, self._poll_events)

    def _load_cache(self) -> None:
        try:
            self.devices = list_devices(self.database)
        except Exception as exc:
            messagebox.showerror("读取缓存失败", str(exc))
            return
        labels = [f"{row.device_id} | {row.equipment_serial} | {int(row.products)}种产品" for row in self.devices.itertuples()]
        self.device_combo["values"] = labels
        self.preprocess_button.configure(state="normal")
        self.analyze_button.configure(state="normal")
        if labels:
            preferred = next((i for i, label in enumerate(labels) if label.startswith("A80 |")), 0)
            self.device_combo.current(preferred)
            self._load_products()
        self.status_var.set(f"缓存已就绪：{len(self.devices)} 个设备/序列号组合")

    def _selected_device(self) -> tuple[str, str] | None:
        index = self.device_combo.current()
        if index < 0 or index >= len(self.devices):
            return None
        row = self.devices.iloc[index]
        return str(row["device_id"]), str(row["equipment_serial"])

    def _load_products(self) -> None:
        selected = self._selected_device()
        if not selected:
            return
        self.products = list_products(self.database, *selected)
        self.device_time_start, self.device_time_end = get_device_time_range(self.database, *selected)
        self._set_time_range()
        self.product_list.delete(0, "end")
        for product in self.products["product"]:
            self.product_list.insert("end", product)
        chosen = 0
        for index, product in enumerate(self.products["product"]):
            if product in EXAMPLE_PRODUCTS:
                self.product_list.selection_set(index)
                chosen += 1
        if chosen == 0 and len(self.products):
            self.product_list.selection_set(0, min(1, len(self.products) - 1))
        self._load_process_rules()

    def _set_time_range(self, days: int | None = None) -> None:
        if not self.device_time_start or not self.device_time_end:
            self.start_var.set("")
            self.end_var.set("")
            return
        start = self.device_time_start
        if days is not None:
            start = max(start, self.device_time_end - timedelta(days=days))
        self.start_var.set(start.strftime("%Y-%m-%d %H:%M:%S"))
        self.end_var.set(self.device_time_end.strftime("%Y-%m-%d %H:%M:%S"))

    def _selected_products(self) -> list[str]:
        return [self.product_list.get(index) for index in self.product_list.curselection()]

    def _load_process_rules(self) -> None:
        products = self._selected_products()
        previous = self._selected_process()
        self.process_rules = list_process_rules(self.database, products)
        available = sorted(
            set(self.process_rules["process_id"].astype(str)),
            key=lambda item: (not item.isdigit(), int(item) if item.isdigit() else item),
        ) if not self.process_rules.empty else []
        self.process_ids = [None, *available]
        automatic_label = f"自动（{'/'.join(available)}）" if available else "自动（无配置工序）"
        labels = [automatic_label, *(f"工序 {process}" for process in available)]
        self.process_combo["values"] = labels
        selected_index = self.process_ids.index(previous) if previous in self.process_ids else 0
        self.process_combo.current(selected_index)
        self._clear_batches()

    def _selected_process(self) -> str | None:
        index = self.process_combo.current()
        return self.process_ids[index] if 0 <= index < len(self.process_ids) else None

    def _clear_batches(self) -> None:
        self.batches = pd.DataFrame()
        self.batch_ids = [None]
        self.batch_combo["values"] = ["全部符合条件的批次"]
        self.batch_combo.current(0)

    def _selected_batch_id(self) -> int | None:
        index = self.batch_combo.current()
        if index < 0 or index >= len(self.batch_ids):
            return None
        return self.batch_ids[index]

    def _refresh_batches(self, preserve_batch_id: int | None = None, show_message: bool = True) -> None:
        selected_device = self._selected_device()
        products = self._selected_products()
        if not selected_device or not products:
            if show_message:
                messagebox.showwarning("请选择条件", "请先选择设备和至少一个产品型号。")
            return
        try:
            self.batches = list_batches(
                self.database,
                *selected_device,
                products,
                include_mixed=not self.exclusive_var.get(),
                start_date=self.start_var.get().strip() or None,
                end_date=self.end_var.get().strip() or None,
                min_duration_minutes=self.min_duration_var.get().strip(),
                process_id=self._selected_process(),
            )
        except Exception as exc:
            if show_message:
                messagebox.showerror("更新批次失败", str(exc))
            else:
                raise
            return
        labels = ["全部符合条件的批次"]
        self.batch_ids = [None]
        for row in self.batches.itertuples():
            begin = pd.to_datetime(row.begin_ts).strftime("%Y-%m-%d %H:%M")
            stop = pd.to_datetime(row.stop_ts).strftime("%m-%d %H:%M")
            labels.append(
                f"批次#{int(row.batch_id)} | {row.products} | {begin} 至 {stop} | {row.duration_minutes:.1f}分钟"
            )
            self.batch_ids.append(int(row.batch_id))
        self.batch_combo["values"] = labels
        selected_index = self.batch_ids.index(preserve_batch_id) if preserve_batch_id in self.batch_ids else 0
        self.batch_combo.current(selected_index)
        if show_message:
            self.status_var.set(f"已更新批次列表：{len(self.batches)} 个批次满足当前条件。")

    def _analyze(self) -> None:
        selected_device = self._selected_device()
        products = self._selected_products()
        if not selected_device or not products:
            messagebox.showwarning("请选择条件", "请选择一个设备和至少一个产品型号。")
            return
        try:
            chosen_batch = self._selected_batch_id()
            self._refresh_batches(preserve_batch_id=chosen_batch, show_message=False)
            chosen_batch = self._selected_batch_id()
            self.summary, self.detail = compare_products(
                self.database,
                *selected_device,
                products,
                include_mixed=not self.exclusive_var.get(),
                start_date=self.start_var.get().strip() or None,
                end_date=self.end_var.get().strip() or None,
                min_duration_minutes=self.min_duration_var.get().strip(),
                batch_id=chosen_batch,
                process_id=self._selected_process(),
            )
        except Exception as exc:
            messagebox.showerror("分析失败", str(exc))
            return
        if self.summary.empty:
            configured_products = set(self.process_rules["product"]) if not self.process_rules.empty else set()
            missing = [product for product in products if product not in configured_products]
            missing_note = f"\n未在Sheet4配置的型号：{'、'.join(missing)}。" if missing else ""
            messagebox.showinfo(
                "没有数据",
                "当前条件没有符合Sheet4工序配置的测试批次。"
                f"{missing_note}\n也可尝试降低最短测试时长或取消“仅使用单产品独占批次”。",
            )
            return
        self._render_summary()
        self._render_detail()
        self._render_charts()
        self.export_button.configure(state="normal")
        matched = int(self.detail["matched"].sum())
        mode = "单产品独占批次" if self.exclusive_var.get() else "独占 + 混合批次POS分摊"
        period = f"{self.start_var.get().strip() or '最早'} 至 {self.end_var.get().strip() or '最晚'}"
        batch_text = f"批次#{chosen_batch}" if chosen_batch is not None else "全部符合条件的批次"
        process_text = self.process_var.get() or "自动筛选"
        self.status_var.set(
            f"分析完成：{len(products)} 个产品，{matched} 个功耗匹配批次；{batch_text}；"
            f"工序：{process_text}；最短时长 {self.min_duration_var.get().strip()} 分钟；时段：{period}；口径：{mode}"
        )

    def _render_summary(self) -> None:
        for item in self.summary_tree.get_children():
            self.summary_tree.delete(item)
        columns = list(self.summary_tree["columns"])
        for _, row in self.summary.iterrows():
            values = []
            for column in columns:
                value = row[column]
                if column in {"平均覆盖率", "测试合格率"}:
                    values.append(f"{value:.1%}")
                elif isinstance(value, float):
                    values.append("—" if pd.isna(value) else f"{value:,.3f}")
                else:
                    values.append(value)
            self.summary_tree.insert("", "end", values=values)

    def _apply_result_columns(self) -> None:
        def visible_columns(tree: ttk.Treeview, groups: dict[str, set[str]]) -> list[str]:
            hidden = {
                column
                for group, columns in groups.items()
                if not self.optional_result_vars[group].get()
                for column in columns
            }
            return [column for column in tree["columns"] if column not in hidden]

        self.summary_tree["displaycolumns"] = visible_columns(self.summary_tree, self.summary_optional_columns)
        self.detail_tree["displaycolumns"] = visible_columns(self.detail_tree, self.detail_optional_columns)

    def _show_result_column_settings(self) -> None:
        dialog = tk.Toplevel(self.root)
        dialog.title("结果列设置")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        frame = ttk.Frame(dialog, padding=14)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text="勾选后在分析结果中显示对应列：").pack(anchor="w", pady=(0, 8))
        for label, variable in self.optional_result_vars.items():
            ttk.Checkbutton(
                frame,
                text=label,
                variable=variable,
                command=self._apply_result_columns,
            ).pack(anchor="w", pady=3)
        buttons = ttk.Frame(frame)
        buttons.pack(fill="x", pady=(10, 0))

        def restore_default() -> None:
            for variable in self.optional_result_vars.values():
                variable.set(False)
            self._apply_result_columns()

        ttk.Button(buttons, text="恢复默认", command=restore_default).pack(side="left")
        ttk.Button(buttons, text="确定", command=dialog.destroy).pack(side="right")
        dialog.grab_set()

    def _render_detail(self) -> None:
        for item in self.detail_tree.get_children():
            self.detail_tree.delete(item)
        for row in self.detail.itertuples():
            batch_type = "独占" if row.product_count == 1 else f"混合分摊({row.allocation_share:.0%})"
            self.detail_tree.insert(
                "", "end",
                values=(
                    f"#{row.batch_id}",
                    row.product,
                    row.process_ids,
                    row.temperature_points,
                    row.begin_ts.strftime("%Y-%m-%d %H:%M:%S"),
                    row.stop_ts.strftime("%Y-%m-%d %H:%M:%S"),
                    f"{row.duration_hours * 60:.1f}",
                    f"{row.pass_rate:.1%} ({row.passed_rows}/{row.row_count})",
                    row.pos_count,
                    batch_type,
                    row.sample_count,
                    f"{row.coverage_ratio:.1%}",
                    "—" if pd.isna(row.allocated_energy_kwh) else f"{row.allocated_energy_kwh:.3f}",
                    "—" if pd.isna(row.avg_power_kw) else f"{row.avg_power_kw:.3f}",
                    "—" if pd.isna(row.peak_power_kw) else f"{row.peak_power_kw:.3f}",
                ),
            )

    def _render_charts(self) -> None:
        self.root.after_idle(self._draw_charts)

    def _draw_charts(self) -> None:
        canvas = self.chart_canvas
        canvas.delete("all")
        width = max(canvas.winfo_width(), 900)
        height = max(canvas.winfo_height(), 360)
        matched = self.detail[self.detail["matched"]] if not self.detail.empty else pd.DataFrame()
        if matched.empty:
            canvas.create_text(width / 2, height / 2, text="选择设备和产品后点击“开始对比”", fill="#64748B", font=("Microsoft YaHei UI", 12))
            return
        palette = ["#2563EB", "#DC2626", "#059669", "#7C3AED", "#EA580C", "#0891B2"]
        midpoint = width // 2
        self._draw_energy_chart(canvas, matched, (0, 0, midpoint, height), palette)
        self._draw_power_boxplot(canvas, matched, (midpoint, 0, width, height), palette)

    def _draw_energy_chart(self, canvas: tk.Canvas, matched: pd.DataFrame, area, palette) -> None:
        x0, y0, x1, y1 = area
        left, right, top, bottom = x0 + 72, x1 - 20, y0 + 46, y1 - 58
        canvas.create_text((left + right) / 2, 20, text="各测试批次分摊电量", font=("Microsoft YaHei UI", 12, "bold"), fill="#0F172A")
        canvas.create_rectangle(left, top, right, bottom, outline="#CBD5E1")
        times = matched["begin_ts"].astype("int64") / 1_000_000_000
        energies = matched["allocated_energy_kwh"].astype(float)
        xmin, xmax = float(times.min()), float(times.max())
        ymin, ymax = 0.0, float(energies.max())
        if xmax <= xmin:
            xmax = xmin + 1
        if ymax <= 0:
            ymax = 1

        def sx(value): return left + (float(value) - xmin) / (xmax - xmin) * (right - left)
        def sy(value): return bottom - (float(value) - ymin) / (ymax - ymin) * (bottom - top)

        for tick in range(5):
            value = ymax * tick / 4
            y = sy(value)
            canvas.create_line(left, y, right, y, fill="#E2E8F0")
            canvas.create_text(left - 8, y, text=f"{value:.0f}", anchor="e", fill="#475569", font=("Microsoft YaHei UI", 8))
        for tick in range(5):
            value = xmin + (xmax - xmin) * tick / 4
            x = sx(value)
            label = pd.to_datetime(value, unit="s").strftime("%Y-%m")
            canvas.create_text(x, bottom + 16, text=label, fill="#475569", font=("Microsoft YaHei UI", 8))
        canvas.create_text(x0 + 17, (top + bottom) / 2, text="kWh", angle=90, fill="#475569", font=("Microsoft YaHei UI", 9))

        for color_index, (product, group) in enumerate(matched.groupby("product")):
            color = palette[color_index % len(palette)]
            ordered = group.sort_values("begin_ts")
            points = []
            for row in ordered.itertuples():
                x = sx(row.begin_ts.timestamp())
                y = sy(row.allocated_energy_kwh)
                points.extend([x, y])
                canvas.create_oval(x - 3, y - 3, x + 3, y + 3, fill=color, outline=color)
            if len(points) >= 4:
                canvas.create_line(*points, fill=color, width=2)
            legend_y = top + color_index * 18
            canvas.create_rectangle(left + 8, legend_y, left + 18, legend_y + 10, fill=color, outline=color)
            canvas.create_text(left + 23, legend_y + 5, text=product, anchor="w", fill="#334155", font=("Consolas", 8))

    def _draw_power_boxplot(self, canvas: tk.Canvas, matched: pd.DataFrame, area, palette) -> None:
        x0, y0, x1, y1 = area
        left, right, top, bottom = x0 + 72, x1 - 24, y0 + 46, y1 - 72
        canvas.create_text((left + right) / 2, 20, text="测试期间设备平均功率分布", font=("Microsoft YaHei UI", 12, "bold"), fill="#0F172A")
        canvas.create_rectangle(left, top, right, bottom, outline="#CBD5E1")
        groups = [(product, group["avg_power_kw"].dropna().astype(float)) for product, group in matched.groupby("product")]
        groups = [(product, values) for product, values in groups if len(values)]
        ymax = max((float(values.max()) for _, values in groups), default=1.0)
        ymax = max(ymax, 1.0)
        for tick in range(5):
            value = ymax * tick / 4
            y = bottom - value / ymax * (bottom - top)
            canvas.create_line(left, y, right, y, fill="#E2E8F0")
            canvas.create_text(left - 8, y, text=f"{value:.1f}", anchor="e", fill="#475569", font=("Microsoft YaHei UI", 8))
        canvas.create_text(x0 + 18, (top + bottom) / 2, text="kW", angle=90, fill="#475569", font=("Microsoft YaHei UI", 9))
        if not groups:
            return
        spacing = (right - left) / len(groups)
        for index, (product, values) in enumerate(groups):
            color = palette[index % len(palette)]
            low, q1, median, q3, high = [float(values.quantile(q)) for q in (0, 0.25, 0.5, 0.75, 1)]
            x = left + spacing * (index + 0.5)
            y_low = bottom - low / ymax * (bottom - top)
            y_q1 = bottom - q1 / ymax * (bottom - top)
            y_med = bottom - median / ymax * (bottom - top)
            y_q3 = bottom - q3 / ymax * (bottom - top)
            y_high = bottom - high / ymax * (bottom - top)
            box_width = min(60, spacing * 0.48)
            canvas.create_line(x, y_low, x, y_high, fill=color, width=2)
            canvas.create_line(x - box_width / 4, y_low, x + box_width / 4, y_low, fill=color, width=2)
            canvas.create_line(x - box_width / 4, y_high, x + box_width / 4, y_high, fill=color, width=2)
            canvas.create_rectangle(x - box_width / 2, y_q3, x + box_width / 2, y_q1, fill="#DBEAFE", outline=color, width=2)
            canvas.create_line(x - box_width / 2, y_med, x + box_width / 2, y_med, fill=color, width=2)
            canvas.create_text(x, bottom + 26, text=product, angle=18, fill="#334155", font=("Consolas", 8))

    def _export(self) -> None:
        if self.summary.empty or self.detail.empty:
            return
        directory = filedialog.askdirectory(title="选择导出目录")
        if not directory:
            return
        output_dir = Path(directory)
        summary_path = output_dir / "产品功耗对比汇总.csv"
        detail_path = output_dir / "产品功耗批次明细.csv"
        self.summary.to_csv(summary_path, index=False, encoding="utf-8-sig")
        build_chinese_detail_export(self.detail).to_csv(detail_path, index=False, encoding="utf-8-sig")
        messagebox.showinfo("导出完成", f"已生成：\n{summary_path}\n{detail_path}")


def main() -> int:
    args = parse_args()
    kanban, eip = resolve_sources(args.search_dir.resolve(), args.kanban, args.eip)
    database = args.database.resolve()
    if args.preprocess_only:
        if args.force or not cache_is_current(database, kanban, eip):
            summary = preprocess(kanban, eip, database, print)
            print(f"预处理完成：{summary['batch_count']:,} 个测试批次")
        else:
            print(f"缓存已是最新：{database}")
        return 0
    root = tk.Tk()
    app = PowerAnalysisApp(root, kanban, eip, database, force=args.force)
    if args.ui_smoke_test:
        if not cache_is_current(database, kanban, eip):
            raise RuntimeError("界面测试要求已有最新缓存")
        app._analyze()
        root.update_idletasks()
        root.update()
        if app.summary.empty or app.detail.empty:
            raise RuntimeError("界面默认对比未生成预期结果")
        root.destroy()
        print(f"UI PASS: {len(app.summary)} 个产品，{int(app.detail['matched'].sum())} 个匹配批次")
        return 0
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
