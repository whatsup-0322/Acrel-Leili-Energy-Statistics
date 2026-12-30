"""Tkinter desktop interface for the Acrel energy statistics assistant."""
from __future__ import annotations

import os
import queue
import threading
import traceback
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

# Keep startup light: reporting/openpyxl are imported only when a report is
# actually written, not while the window is opening.
from . import config, service
from .models import PeriodSpec, ReportSnapshot

NAVY = "#1F3864"
BLUE = "#2F5597"
PALE_BLUE = "#F2F5FA"
MID_BLUE = "#D9E2F3"
CARD_BORDER = "#D5DEEB"
TEXT_MUTED = "#667085"
SUCCESS = "#198754"
DANGER = "#C00000"
WARNING = "#B45309"
FONT = "微软雅黑"


def _center(win: tk.Misc, width: int, height: int) -> None:
    win.update_idletasks()
    sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
    x = max(0, (sw - width) // 2)
    y = max(0, (sh - height) // 3)
    win.geometry(f"{width}x{height}+{x}+{y}")


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        # The app opts into Windows DPI awareness for crisp text. Tk would then
        # enlarge every font along with the DPI while our geometry stays in
        # pixels, overflowing fixed-width tables on 125%/150% displays. Keep
        # the tested 96-DPI widget metrics so the whole window always fits.
        try:
            self.tk.call("tk", "scaling", 96.0 / 72.0)
        except Exception:
            pass
        self.title(f"{config.APP_TITLE}  v{config.APP_VERSION}")
        self.configure(bg=PALE_BLUE)
        self.minsize(1020, 690)
        _center(self, 1180, 760)
        try:
            self.iconbitmap(default=str(config.app_icon_path()))
        except Exception:
            pass

        self.catalog: dict[str, Any] = {"projects": [], "meters": []}
        self.current_project_id: str | None = None
        self.current_project_name: str = ""
        self.project_iids: dict[str, str] = {}
        self.current_meters: list[dict[str, Any]] = []
        self.checked: set[str] = set()
        # Selection order is meaningful: for two meters the first is the
        # baseline (existing customer data) and the second is the comparison.
        self.checked_order: list[str] = []
        self.meter_by_row: dict[str, dict[str, Any]] = {}
        self.queue: queue.Queue = queue.Queue()
        self.running = False
        self._exporting = False
        self._closing = False
        self._startup_continued = False
        self.progress_bar: ttk.Progressbar | None = None
        self._build_style()
        self._build_ui()
        self.after(100, self._poll_queue)
        self.after(350, self._initial_load)

    # ------------------------------------------------------------------ style
    def _build_style(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure(".", font=(FONT, 10), background=PALE_BLUE)
        style.configure("Card.TFrame", background="#FFFFFF")
        style.configure("TFrame", background=PALE_BLUE)
        style.configure("TLabel", background="#FFFFFF", foreground=NAVY, font=(FONT, 10))
        style.configure("Muted.TLabel", background="#FFFFFF", foreground=TEXT_MUTED, font=(FONT, 9))
        style.configure(
            "Primary.TButton",
            font=(FONT, 11, "bold"),
            foreground="#FFFFFF",
            background=BLUE,
            padding=(18, 10),
            borderwidth=0,
            focusthickness=0,
        )
        style.map(
            "Primary.TButton",
            background=[("disabled", "#9DB2D0"), ("pressed", NAVY), ("active", NAVY)],
            foreground=[("disabled", "#F2F5FA")],
        )
        style.configure(
            "Secondary.TButton",
            font=(FONT, 9),
            foreground=NAVY,
            background=MID_BLUE,
            padding=(10, 5),
            borderwidth=0,
            focusthickness=0,
        )
        style.map(
            "Secondary.TButton",
            background=[("disabled", "#EDF1F7"), ("pressed", "#B4C6E7"), ("active", "#C9D8F0")],
            foreground=[("disabled", "#98A2B3")],
        )
        style.configure(
            "Link.TButton",
            font=(FONT, 9),
            foreground="#FFFFFF",
            background=NAVY,
            padding=(10, 6),
            borderwidth=0,
            focusthickness=0,
        )
        style.map("Link.TButton", background=[("active", "#2B4C86")])
        style.configure(
            "App.TEntry",
            fieldbackground="#FFFFFF",
            foreground=NAVY,
            bordercolor="#C8D3E3",
            lightcolor="#C8D3E3",
            darkcolor="#C8D3E3",
            padding=(7, 5),
        )
        style.configure(
            "App.Treeview",
            background="#FFFFFF",
            fieldbackground="#FFFFFF",
            foreground=NAVY,
            rowheight=31,
            font=(FONT, 10),
            borderwidth=0,
        )
        style.configure(
            "App.Treeview.Heading",
            background=MID_BLUE,
            foreground=NAVY,
            font=(FONT, 9, "bold"),
            padding=(6, 7),
            relief="flat",
        )
        style.map("App.Treeview.Heading", background=[("active", "#C9D8F0")])
        style.map(
            "App.Treeview",
            background=[("selected", "#DCE6F5")],
            foreground=[("selected", NAVY)],
        )
        style.configure(
            "App.Horizontal.TProgressbar",
            troughcolor="#E8EEF7",
            background=BLUE,
            bordercolor="#E8EEF7",
            lightcolor=BLUE,
            darkcolor=BLUE,
            thickness=8,
        )

    # --------------------------------------------------------------------- UI
    def _build_ui(self) -> None:
        # Banner
        banner = tk.Frame(self, bg=NAVY, height=78)
        banner.pack(fill="x")
        banner.pack_propagate(False)
        left = tk.Frame(banner, bg=NAVY)
        left.pack(side="left", padx=24, pady=12)
        tk.Label(
            left, text="安科瑞 IoT · 耗电统计助手", bg=NAVY, fg="#FFFFFF",
            font=(FONT, 19, "bold"),
        ).pack(anchor="w")
        tk.Label(
            left, text="自动获取项目与电表数据，生成规范化的耗电确认与对比统计表",
            bg=NAVY, fg="#C9D8F0", font=(FONT, 9),
        ).pack(anchor="w", pady=(2, 0))
        actions = tk.Frame(banner, bg=NAVY)
        actions.pack(side="right", padx=22)
        ttk.Button(actions, text="更改输出目录", style="Link.TButton", command=self._open_output_dir).pack(side="right", padx=(8, 0))
        ttk.Button(actions, text="API 设置", style="Link.TButton", command=self._open_settings).pack(side="right")

        body = tk.Frame(self, bg=PALE_BLUE)
        body.pack(fill="both", expand=True, padx=16, pady=(14, 0))
        body.grid_columnconfigure(0, weight=0, minsize=310)
        body.grid_columnconfigure(1, weight=1)
        body.grid_rowconfigure(0, weight=1)

        # ---------------- Projects card
        proj_card = tk.Frame(body, bg="#FFFFFF", highlightbackground=CARD_BORDER, highlightthickness=1)
        proj_card.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        header = tk.Frame(proj_card, bg="#FFFFFF")
        header.pack(fill="x", padx=14, pady=(12, 6))
        tk.Label(header, text="项目列表", bg="#FFFFFF", fg=NAVY, font=(FONT, 12, "bold")).pack(side="left")
        self.lbl_project_count = tk.Label(header, text="", bg="#FFFFFF", fg=TEXT_MUTED, font=(FONT, 9))
        self.lbl_project_count.pack(side="right")
        search_wrap = tk.Frame(proj_card, bg="#FFFFFF")
        search_wrap.pack(fill="x", padx=14, pady=(2, 8))
        self.var_project_search = tk.StringVar()
        self.var_project_search.trace_add("write", lambda *_: self._fill_projects())
        self.entry_project_search = ttk.Entry(
            search_wrap, textvariable=self.var_project_search, style="App.TEntry", font=(FONT, 10)
        )
        self.entry_project_search.pack(fill="x")
        # Placeholder-like hint is shown as a small label above the entry; no focus hacks needed.
        self.entry_project_search.insert(0, "")
        hint = tk.Label(proj_card, text="输入项目名称或编号筛选", bg="#FFFFFF", fg="#98A2B3", font=(FONT, 8), anchor="w")
        hint.pack(fill="x", padx=16, pady=(0, 6))

        proj_tree_wrap = tk.Frame(proj_card, bg="#FFFFFF")
        proj_tree_wrap.pack(fill="both", expand=True, padx=8)
        self.projects_tree = ttk.Treeview(
            proj_tree_wrap, columns=("name", "meters"), show="headings",
            selectmode="browse", style="App.Treeview", height=11,
        )
        self.projects_tree.heading("name", text="项目名称", anchor="w")
        self.projects_tree.heading("meters", text="电表", anchor="center")
        self.projects_tree.column("name", width=238, minwidth=160, anchor="w", stretch=True)
        self.projects_tree.column("meters", width=42, minwidth=38, anchor="center", stretch=False)
        pscroll = ttk.Scrollbar(proj_tree_wrap, orient="vertical", command=self.projects_tree.yview)
        self.projects_tree.configure(yscrollcommand=pscroll.set)
        self.projects_tree.pack(side="left", fill="both", expand=True)
        pscroll.pack(side="right", fill="y")
        self.projects_tree.bind("<<TreeviewSelect>>", self._on_project_selected)
        self.projects_tree.bind("<MouseWheel>", lambda e: self._scroll_tree(self.projects_tree, e))

        # ---------------- Right side
        right = tk.Frame(body, bg=PALE_BLUE)
        right.grid(row=0, column=1, sticky="nsew")
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(0, weight=1)

        meter_card = tk.Frame(right, bg="#FFFFFF", highlightbackground=CARD_BORDER, highlightthickness=1)
        meter_card.grid(row=0, column=0, sticky="nsew")
        meter_card.grid_rowconfigure(4, weight=1)
        meter_card.grid_columnconfigure(0, weight=1)

        # Project title row
        head = tk.Frame(meter_card, bg="#FFFFFF")
        head.grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 4))
        self.lbl_current_project = tk.Label(
            head, text="请选择左侧项目", bg="#FFFFFF", fg=NAVY, font=(FONT, 14, "bold"), anchor="w"
        )
        self.lbl_project_meta = tk.Label(head, text="", bg="#FFFFFF", fg=TEXT_MUTED, font=(FONT, 9))
        self.btn_threshold = ttk.Button(
            head, text="高级阈值设置…", style="Secondary.TButton", command=self._open_thresholds, state="disabled"
        )
        self.btn_threshold.pack(side="right")
        self.btn_period = ttk.Button(head, text="同表前后对比…", style="Secondary.TButton",
                                     command=self._open_periods, state="disabled")
        self.btn_period.pack(side="right", padx=(0, 8))
        self.lbl_current_project.pack(side="left")
        self.lbl_project_meta.pack(side="left", padx=(10, 0), pady=(5, 0))
        tk.Frame(meter_card, bg="#E8EEF7", height=1).grid(row=1, column=0, sticky="ew", padx=16)

        # Meter actions
        mact = tk.Frame(meter_card, bg="#FFFFFF")
        mact.grid(row=2, column=0, sticky="ew", padx=16, pady=(8, 6))
        tk.Label(mact, text="电表列表（点击行勾选）", bg="#FFFFFF", fg=NAVY, font=(FONT, 10, "bold")).pack(side="left")
        self.lbl_selected = tk.Label(mact, text="已选 0 只", bg="#FFFFFF", fg=BLUE, font=(FONT, 9, "bold"))
        self.lbl_selected.pack(side="left", padx=(12, 0))
        ttk.Button(mact, text="清空", style="Secondary.TButton", command=self._clear_checked).pack(side="right", padx=(6, 0))
        ttk.Button(mact, text="全选", style="Secondary.TButton", command=self._check_all).pack(side="right", padx=(6, 0))

        # Meter table
        mtable = tk.Frame(meter_card, bg="#FFFFFF")
        mtable.grid(row=4, column=0, sticky="nsew", padx=10)
        self.meters_tree = ttk.Treeview(
            mtable, columns=("check", "meterId", "name", "model"), show="headings",
            selectmode="none", style="App.Treeview", height=7,
        )
        self.meters_tree.heading("check", text="选", anchor="center")
        self.meters_tree.heading("meterId", text="电表编号", anchor="w")
        self.meters_tree.heading("name", text="设备名称", anchor="w")
        self.meters_tree.heading("model", text="设备型号", anchor="center")
        self.meters_tree.column("check", width=44, minwidth=44, anchor="center", stretch=False)
        self.meters_tree.column("meterId", width=165, minwidth=140, anchor="w", stretch=False)
        self.meters_tree.column("name", width=300, minwidth=180, anchor="w", stretch=True)
        self.meters_tree.column("model", width=105, minwidth=90, anchor="center", stretch=False)
        mscroll = ttk.Scrollbar(mtable, orient="vertical", command=self.meters_tree.yview)
        self.meters_tree.configure(yscrollcommand=mscroll.set)
        self.meters_tree.pack(side="left", fill="both", expand=True)
        mscroll.pack(side="right", fill="y")
        self.meters_tree.bind("<Button-1>", self._on_meter_click)
        self.meters_tree.bind("<MouseWheel>", lambda e: self._scroll_tree(self.meters_tree, e))

        # ---------------- Control card
        ctrl = tk.Frame(right, bg="#FFFFFF", highlightbackground=CARD_BORDER, highlightthickness=1)
        ctrl.grid(row=1, column=0, sticky="ew", pady=(12, 0))
        ctrl.grid_columnconfigure(5, weight=1)
        tk.Label(ctrl, text="统计日期", bg="#FFFFFF", fg=NAVY, font=(FONT, 10, "bold")).grid(row=0, column=0, padx=(16, 8), pady=(13, 4), sticky="w")
        self.var_start = tk.StringVar(value=(config.max_complete_date() - timedelta(days=29)).isoformat())
        self.var_end = tk.StringVar(value=config.max_complete_date().isoformat())
        self.entry_start = ttk.Entry(ctrl, textvariable=self.var_start, width=12, style="App.TEntry", font=(FONT, 10), justify="center")
        self.entry_start.grid(row=0, column=1, pady=(13, 4), padx=(0, 6), sticky="w")
        tk.Label(ctrl, text="至", bg="#FFFFFF", fg=TEXT_MUTED, font=(FONT, 10)).grid(row=0, column=2, padx=2, pady=(13, 4))
        self.entry_end = ttk.Entry(ctrl, textvariable=self.var_end, width=12, style="App.TEntry", font=(FONT, 10), justify="center")
        self.entry_end.grid(row=0, column=3, pady=(13, 4), padx=(6, 10), sticky="w")
        quick = tk.Frame(ctrl, bg="#FFFFFF")
        quick.grid(row=0, column=4, pady=(13, 4), sticky="w")
        for text, days in (("近7天", 7), ("近30天", 30), ("近90天", 90)):
            ttk.Button(quick, text=text, style="Secondary.TButton", command=lambda d=days: self._preset_days(d)).pack(side="left", padx=(0, 5))
        self.btn_generate = ttk.Button(
            ctrl, text="预览耗电统计", style="Primary.TButton", command=self._generate, state="disabled"
        )
        self.btn_generate.grid(row=0, column=5, padx=(10, 16), pady=(10, 4), sticky="e")
        tk.Label(
            ctrl,
            text="单表 → 耗电确认表 ｜ 双表 → 节电对比确认表（按模板） ｜ 3 表及以上 → 对比总览 + 每表一页明细",
            bg="#FFFFFF", fg=TEXT_MUTED, font=(FONT, 9), anchor="w",
        ).grid(row=1, column=0, columnspan=6, sticky="w", padx=16, pady=(0, 2))
        tk.Label(
            ctrl,
            text="耗电取电表正向有功电量（EPI 日差值）；工作时间按超过运行阈值的 5 分钟功率样本累计；仅计入工作时间大于 0 的运行日。",
            bg="#FFFFFF", fg=TEXT_MUTED, font=(FONT, 9), anchor="w",
        ).grid(row=2, column=0, columnspan=6, sticky="w", padx=16, pady=(0, 10))

        # ---------------- Status bar
        status = tk.Frame(self, bg=PALE_BLUE)
        status.pack(fill="x", padx=18, pady=(8, 12))
        self.var_status = tk.StringVar(value="正在准备…")
        self.lbl_status = tk.Label(status, textvariable=self.var_status, bg=PALE_BLUE, fg=TEXT_MUTED, font=(FONT, 9), anchor="w")
        self.lbl_status.pack(side="left")
        self.lbl_output = tk.Label(status, text=f"输出目录：{config.OUTPUT_DIR}", bg=PALE_BLUE, fg=TEXT_MUTED, font=(FONT, 9))
        self.lbl_output.pack(side="right")
        self.progress_bar = ttk.Progressbar(self, style="App.Horizontal.TProgressbar", mode="determinate", maximum=100)
        self.progress_bar.pack(fill="x", padx=18, pady=(0, 8))

        self._bind_shortcuts()

    def _bind_shortcuts(self) -> None:
        self.bind("<F5>", lambda _e: self._refresh_catalog_async())
        self.bind("<Control-g>", lambda _e: self._generate())
        self.entry_project_search.bind("<Escape>", lambda _e: self.var_project_search.set(""))

    # ---------------------------------------------------------------- helpers
    @staticmethod
    def _scroll_tree(tree: ttk.Treeview, event) -> str:
        delta = int(-event.delta / 120) if event.delta else 0
        tree.yview_scroll(delta * 3, "units")
        return "break"

    def _set_status(self, text: str, color: str = TEXT_MUTED) -> None:
        self.var_status.set(text)
        self.lbl_status.configure(fg=color)

    def _set_progress(self, value: float | None) -> None:
        if self.progress_bar is None:
            return
        if value is None:
            self.progress_bar.configure(mode="indeterminate")
            self.progress_bar.start(12)
        else:
            try:
                self.progress_bar.stop()
            except Exception:
                pass
            self.progress_bar.configure(mode="determinate")
            self.progress_bar["value"] = max(0.0, min(100.0, value))

    # ---------------------------------------------------------------- startup
    def _initial_load(self) -> None:
        self.catalog = service.load_catalog()
        self._fill_projects()
        n_proj, n_meter = len(self.catalog.get("projects", [])), len(self.catalog.get("meters", []))
        self._set_status(f"已加载项目目录：{n_proj} 个项目、{n_meter} 只电表", TEXT_MUTED)
        if not config.output_dir_configured():
            self._startup_continued = False
            self._set_status("首次使用：请先确认耗电统计报表的输出文件夹。", BLUE)
            self.after(250, lambda: self._open_output_dir(first_run=True))
            return
        self._continue_startup()

    def _continue_startup(self) -> None:
        """After the first-run output folder confirmation, resume normal startup."""
        if self._startup_continued or self._closing:
            return
        self._startup_continued = True
        token = config.load_token()
        if not token:
            self._set_status("尚未配置 API Key。请点击右上角“API 设置”填写；配置后即可在线更新项目目录。", DANGER)
            self.after(250, self._open_settings_first_run)
        else:
            # Auto refresh on startup, keeping the bundled verified catalog if offline.
            self.after(200, lambda: self._refresh_catalog_async(silent=True))

    def _open_settings_first_run(self) -> None:
        if not self._closing:
            self._open_settings(first_run=True)

    # ------------------------------------------------------------ project list
    def _fill_projects(self, select_id: str | None = None) -> None:
        if not hasattr(self, "projects_tree"):
            return
        keyword = self.var_project_search.get().strip().casefold()
        counts: dict[str, int] = {}
        for m in self.catalog.get("meters", []):
            counts[str(m.get("projectId"))] = counts.get(str(m.get("projectId")), 0) + 1
        projects = service.projects_for_display(self.catalog)
        filtered = [
            p for p in projects
            if not keyword
            or keyword in str(p.get("projectName", "")).casefold()
            or keyword in str(p.get("projectId", "")).casefold()
        ]
        self.projects_tree.delete(*self.projects_tree.get_children())
        self.project_iids.clear()
        want_iid = None
        for p in filtered:
            pid = str(p.get("projectId"))
            iid = f"p{pid}"
            self.project_iids[iid] = pid
            self.projects_tree.insert(
                "", "end", iid=iid, values=(p.get("projectName") or f"项目{pid}", counts.get(pid, 0))
            )
            if pid == (select_id or self.current_project_id):
                want_iid = iid
        self.lbl_project_count.configure(text=f"共 {len(filtered)} 个")
        if want_iid:
            self.projects_tree.selection_set(want_iid)
            self.projects_tree.see(want_iid)
        elif not filtered:
            self._show_project(None)

    def _on_project_selected(self, _event=None) -> None:
        sel = self.projects_tree.selection()
        if not sel:
            return
        pid = self.project_iids.get(sel[0])
        if pid:
            self._show_project(pid)

    def _show_project(self, pid: str | None) -> None:
        self.current_project_id = pid
        self.checked.clear()
        self.checked_order.clear()
        self.current_meters = []
        self.meter_by_row.clear()
        if hasattr(self, "meters_tree"):
            self.meters_tree.delete(*self.meters_tree.get_children())
        if not pid:
            self.current_project_name = ""
            self.lbl_current_project.configure(text="请选择左侧项目")
            self.lbl_project_meta.configure(text="")
            self._update_selected_label()
            self.btn_generate.configure(state="disabled")
            self.btn_threshold.configure(state="disabled")
            return
        project = next(
            (p for p in self.catalog.get("projects", []) if str(p.get("projectId")) == pid), None
        )
        self.current_project_name = str(project.get("projectName") if project else f"项目{pid}")
        self.current_meters = service.project_meters(self.catalog, pid)
        self.meter_by_row = {str(m["rowId"]): m for m in self.current_meters}
        self.lbl_current_project.configure(text=self.current_project_name)
        self.lbl_project_meta.configure(text=f"项目编号 {pid} · {len(self.current_meters)} 只电表")
        for m in self.current_meters:
            rid = str(m["rowId"])
            self.meters_tree.insert(
                "", "end", iid=rid,
                values=("○", m.get("meterId", ""), m.get("meterName", ""), m.get("deviceName", "")),
            )
        self._update_selected_label()
        self.btn_threshold.configure(state="normal" if self.current_meters else "disabled")
        self._update_generate_state()

    # ----------------------------------------------------------- meter checks
    def _on_meter_click(self, event) -> None:
        row = self.meters_tree.identify_row(event.y)
        if not row:
            return
        self._toggle_meter(str(row))

    def _toggle_meter(self, rid: str) -> None:
        if rid in self.checked:
            self.checked.remove(rid)
            if rid in self.checked_order:
                self.checked_order.remove(rid)
            mark = "○"
        else:
            self.checked.add(rid)
            self.checked_order.append(rid)
            mark = "●"
        if not self.meters_tree.exists(rid):
            return
        vals = list(self.meters_tree.item(rid, "values"))
        vals[0] = mark
        self.meters_tree.item(rid, values=vals)
        self._update_selected_label()

    def _check_all(self) -> None:
        self.checked_order = [str(m["rowId"]) for m in self.current_meters]
        self.checked = set(self.checked_order)
        for rid in self.checked:
            if self.meters_tree.exists(rid):
                vals = list(self.meters_tree.item(rid, "values"))
                vals[0] = "●"
                self.meters_tree.item(rid, values=vals)
        self._update_selected_label()

    def _clear_checked(self) -> None:
        for rid in list(self.checked):
            if self.meters_tree.exists(rid):
                vals = list(self.meters_tree.item(rid, "values"))
                vals[0] = "○"
                self.meters_tree.item(rid, values=vals)
        self.checked.clear()
        self.checked_order.clear()
        self._update_selected_label()

    def _update_selected_label(self) -> None:
        n = len(self.checked)
        if n == 2:
            text = "已选 2 只（先选=基准，后选=对比）"
        else:
            text = f"已选 {n} 只"
        self.lbl_selected.configure(text=text)
        self._update_generate_state()

    def _selected_meters(self) -> list[dict[str, Any]]:
        return [
            self.meter_by_row[rid]
            for rid in self.checked_order
            if rid in self.checked and rid in self.meter_by_row
        ]

    def _update_generate_state(self) -> None:
        state = "normal" if (not self.running and self.current_meters and self.checked) else "disabled"
        self.btn_generate.configure(state=state)
        self.btn_period.configure(state="normal" if self.current_meters and not self.running else "disabled")

    # ------------------------------------------------------------- date tools
    def _preset_days(self, days: int) -> None:
        end = config.max_complete_date()
        start = end - timedelta(days=days - 1)
        self.var_start.set(start.isoformat())
        self.var_end.set(end.isoformat())

    def _read_dates(self) -> tuple[date, date]:
        try:
            start = datetime.strptime(self.var_start.get().strip(), "%Y-%m-%d").date()
            end = datetime.strptime(self.var_end.get().strip(), "%Y-%m-%d").date()
        except ValueError as exc:
            raise ValueError("日期格式应为 YYYY-MM-DD，例如 2026-12-01") from exc
        latest = config.max_complete_date()
        if start > end:
            raise ValueError("开始日期不能晚于结束日期")
        if end > latest:
            raise ValueError(f"结束日期最晚只能选择昨天（{latest.isoformat()}），今天的数据需次日才完整")
        if (end - start).days + 1 > 366:
            raise ValueError("单次统计区间最长为 366 天，请缩短日期范围")
        return start, end

    # ---------------------------------------------------------------- catalog
    def _refresh_catalog_async(self, silent: bool = False) -> None:
        if self.running:
            if not silent:
                messagebox.showinfo("请稍候", "当前有任务正在执行，请等待完成后再刷新列表。", parent=self)
            return
        token = config.load_token()
        if not token:
            if not silent:
                self._open_settings(first_run=True)
            return
        self.running = True
        self._update_generate_state()
        self._set_progress(0)
        self._set_status("正在更新项目与电表目录…", BLUE)

        def worker():
            try:
                obj = service.refresh_catalog(token, lambda stage, done, total, detail: self.queue.put(("progress", stage, done, total, detail)))
                self.queue.put(("catalog_done", obj))
            except Exception as exc:  # noqa: BLE001
                self.queue.put(("catalog_error", str(exc), silent))
            finally:
                self.queue.put(("finished",))

        threading.Thread(target=worker, daemon=True).start()

    # ----------------------------------------------------------- output folder
    def _open_output_dir(self, first_run: bool = False) -> None:
        """First-run output folder confirmation, also used as the change-folder entry."""
        if self._closing:
            return
        dlg = tk.Toplevel(self)
        dlg.title("确认输出目录" if first_run else "更改输出目录")
        dlg.configure(bg="#FFFFFF")
        dlg.transient(self)
        dlg.grab_set()
        _center(dlg, 650, 350)
        heading = "首次使用 · 确认报表输出目录" if first_run else "更改报表输出目录"
        tk.Label(dlg, text=heading, bg="#FFFFFF", fg=NAVY, font=(FONT, 14, "bold")).pack(anchor="w", padx=24, pady=(20, 6))
        desc = (
            "请确认以后生成的耗电统计报表保存在哪里。确认后会记住此目录；\n"
            "以后可随时点击右上角「更改输出目录」修改。"
            if first_run
            else "选择新的报表保存位置。更改后新生成的报表会保存到新目录，\n已有文件不会移动，报表格式模板也不会改变。"
        )
        tk.Label(dlg, text=desc, bg="#FFFFFF", fg=TEXT_MUTED, font=(FONT, 10), justify="left", anchor="w").pack(fill="x", padx=24, pady=(0, 14))
        tk.Label(dlg, text="输出文件夹", bg="#FFFFFF", fg=NAVY, font=(FONT, 10, "bold")).pack(anchor="w", padx=24, pady=(0, 5))
        var_dir = tk.StringVar(value=str(config.OUTPUT_DIR))
        entry = ttk.Entry(dlg, textvariable=var_dir, style="App.TEntry", font=(FONT, 10))
        entry.pack(fill="x", padx=24, ipady=4)
        tk.Label(
            dlg,
            text="报表文件命名：项目名称-耗电统计-生成日期.xlsx",
            bg="#FFFFFF", fg=TEXT_MUTED, font=(FONT, 9), anchor="w",
        ).pack(fill="x", padx=24, pady=(8, 0))
        row = tk.Frame(dlg, bg="#FFFFFF")
        row.pack(fill="x", padx=24, pady=(40, 0))

        def choose_folder() -> None:
            current = Path(var_dir.get().strip().strip('"'))
            seed = current
            try:
                while not seed.exists() and seed.parent != seed:
                    seed = seed.parent
            except OSError:
                seed = Path.home()
            chosen = filedialog.askdirectory(
                parent=dlg,
                title="选择耗电统计报表输出文件夹",
                initialdir=str(seed if seed.is_dir() else Path.home()),
                mustexist=False,
            )
            if chosen:
                var_dir.set(str(Path(chosen)))

        def confirm() -> None:
            try:
                target = config.set_output_dir(var_dir.get())
            except ValueError as exc:
                messagebox.showerror("无法使用该目录", str(exc), parent=dlg)
                return
            self.lbl_output.configure(text=f"输出目录：{target}")
            try:
                dlg.grab_release()
            except Exception:
                pass
            dlg.destroy()
            self._set_status(
                f"输出目录已{'确认' if first_run else '更新'}：{target}",
                SUCCESS,
            )
            if first_run or not self._startup_continued:
                self._continue_startup()

        def open_folder() -> None:
            self._open_output_folder(dlg)

        ttk.Button(row, text="更换文件夹…", style="Secondary.TButton", command=choose_folder).pack(side="left")
        ttk.Button(row, text="打开当前文件夹", style="Secondary.TButton", command=open_folder).pack(side="left", padx=(8, 0))
        if not first_run:
            ttk.Button(row, text="取消", style="Secondary.TButton", command=dlg.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(
            row, text="确认并继续" if first_run else "保存新目录", style="Primary.TButton", command=confirm
        ).pack(side="right")
        dlg.protocol("WM_DELETE_WINDOW", dlg.destroy)
        entry.focus_set()

    # --------------------------------------------------------------- settings
    def _open_settings(self, first_run: bool = False) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("API 设置")
        dlg.configure(bg="#FFFFFF")
        dlg.transient(self)
        dlg.grab_set()
        _center(dlg, 520, 330)
        tk.Label(dlg, text="安科瑞 IoT API 设置", bg="#FFFFFF", fg=NAVY, font=(FONT, 14, "bold")).pack(anchor="w", padx=22, pady=(18, 4))
        tk.Label(
            dlg, text="从 iot.acrel.cn 网页登录后的会话中获取 token。密钥仅使用 Windows DPAPI\n加密保存在当前用户目录，不会写入日志或输出文件。",
            bg="#FFFFFF", fg=TEXT_MUTED, font=(FONT, 9), justify="left",
        ).pack(anchor="w", padx=22, pady=(0, 12))
        wrap = tk.Frame(dlg, bg="#FFFFFF")
        wrap.pack(fill="x", padx=22)
        tk.Label(wrap, text="API Key", bg="#FFFFFF", fg=NAVY, font=(FONT, 10, "bold")).pack(anchor="w", pady=(0, 4))
        var_token = tk.StringVar(value=config.load_token())
        entry = ttk.Entry(wrap, textvariable=var_token, show="•", style="App.TEntry", font=(FONT, 10))
        entry.pack(fill="x")
        var_show = tk.BooleanVar(value=False)
        def toggle_show():
            entry.configure(show="" if var_show.get() else "•")
        tk.Checkbutton(
            wrap, text="显示 API Key", variable=var_show, command=toggle_show,
            bg="#FFFFFF", fg=TEXT_MUTED, font=(FONT, 9), activebackground="#FFFFFF", selectcolor="#FFFFFF",
            highlightthickness=0, bd=0,
        ).pack(anchor="w", pady=(6, 0))
        row = tk.Frame(dlg, bg="#FFFFFF")
        row.pack(fill="x", padx=22, pady=(18, 0))
        def save_and_refresh():
            token = var_token.get().strip()
            if not token:
                messagebox.showwarning("API Key 为空", "请输入 API Key。", parent=dlg)
                return
            try:
                config.save_token(token)
            except Exception as exc:  # noqa: BLE001
                messagebox.showerror("保存失败", f"无法保存 API Key：{exc}", parent=dlg)
                return
            dlg.destroy()
            self._set_status("API Key 已加密保存，正在更新项目与电表目录…", SUCCESS)
            self.after(100, lambda: self._refresh_catalog_async(silent=not first_run))
            # If refresh was blocked by running state, still inform.
        if not first_run:
            def clear_token():
                if messagebox.askyesno("清除 API Key", "确定清除已保存的 API Key 吗？", parent=dlg):
                    try:
                        config.save_token("")
                    except Exception as exc:  # noqa: BLE001
                        messagebox.showerror("清除失败", str(exc), parent=dlg)
                        return
                    dlg.destroy()
                    self._set_status("已清除 API Key。", TEXT_MUTED)
            ttk.Button(row, text="清除", style="Secondary.TButton", command=clear_token).pack(side="left")
        ttk.Button(row, text="取消", style="Secondary.TButton", command=dlg.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(row, text="保存并刷新目录", style="Primary.TButton", command=save_and_refresh).pack(side="right")
        entry.focus_set()
        dlg.protocol("WM_DELETE_WINDOW", dlg.destroy)

    # -------------------------------------------------------------- thresholds
    def _open_thresholds(self) -> None:
        if not self.current_project_id or not self.current_meters:
            messagebox.showinfo("高级阈值设置", "请先选择一个有电表的项目。", parent=self)
            return
        if self.running:
            messagebox.showinfo("请稍候", "任务执行中，请完成后再修改阈值。", parent=self)
            return
        overrides = config.load_overrides()
        dlg = tk.Toplevel(self)
        dlg.title("高级阈值设置")
        dlg.configure(bg="#FFFFFF")
        dlg.transient(self)
        dlg.grab_set()
        _center(dlg, 960, 650)
        dlg.minsize(860, 590)
        tk.Label(dlg, text=f"高级阈值设置 · {self.current_project_name}", bg="#FFFFFF", fg=NAVY, font=(FONT, 14, "bold")).pack(anchor="w", padx=18, pady=(15, 2))
        tk.Label(
            dlg, text="默认阈值 = max(0.50, 额定功率 × 5%)；手动额定功率按 5% 折算，手动阈值则直接生效。修改只影响所选电表。",
            bg="#FFFFFF", fg=TEXT_MUTED, font=(FONT, 9),
        ).pack(anchor="w", padx=18, pady=(0, 8))
        # Reserve the action bar and editor at the bottom before the expanding
        # table. This keeps “确认保存” visible even with a long meter list or a
        # smaller screen; only the table area scrolls.
        var_feedback = tk.StringVar(value="请选择电表并修改阈值，然后点击右侧「确认保存」。")
        feedback_state: dict[str, Any] = {"loading": False, "label": None, "sticky_rid": None}
        btns = tk.Frame(dlg, bg="#FFFFFF")
        btns.pack(side="bottom", fill="x", padx=18, pady=(8, 12))
        form = tk.Frame(dlg, bg="#F2F5FA")
        form.pack(side="bottom", fill="x", padx=12, pady=(10, 0))
        table = tk.Frame(dlg, bg="#FFFFFF")
        table.pack(fill="both", expand=True, padx=12)
        columns = ("meterId", "name", "eff", "basis", "manual")
        tree = ttk.Treeview(table, columns=columns, show="headings", style="App.Treeview", selectmode="browse", height=12)
        for key, text, width, stretch in (
            ("meterId", "电表编号", 150, False), ("name", "设备名称", 210, True),
            ("eff", "生效阈值(kW)", 95, False), ("basis", "阈值依据", 200, True),
            ("manual", "手动设置", 110, False),
        ):
            tree.heading(key, text=text)
            tree.column(key, width=width, minwidth=60, anchor="center" if key in ("eff", "manual") else "w", stretch=stretch)
        sb = ttk.Scrollbar(table, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        tree.column("name", anchor="w")
        tree.column("basis", anchor="w")

        def fill_table(select_rid: str | None = None) -> None:
            tree.delete(*tree.get_children())
            for m in self.current_meters:
                rid = str(m["rowId"])
                thr, basis, manual = service.resolve_threshold(m, overrides)
                ov = overrides.get(rid) or {}
                manual_text = "额定:" + f"{ov['rated']:g}" if "rated" in ov else ("阈值:" + f"{ov['threshold']:g}" if "threshold" in ov else "自动")
                tree.insert("", "end", iid=rid, values=(m.get("meterId", ""), m.get("meterName", ""), f"{thr:.3f}", basis, manual_text))
            if select_rid and tree.exists(select_rid):
                tree.selection_set(select_rid)
                tree.see(select_rid)
        fill_table()

        tk.Label(form, text="所选电表", bg="#F2F5FA", fg=NAVY, font=(FONT, 9, "bold")).grid(row=0, column=0, padx=(12, 6), pady=10, sticky="w")
        var_selected = tk.StringVar(value="（请在上表选择电表）")
        tk.Label(form, textvariable=var_selected, bg="#F2F5FA", fg=BLUE, font=(FONT, 9), anchor="w", width=38).grid(row=0, column=1, columnspan=5, sticky="w")
        tk.Label(form, text="手动额定功率(kW)", bg="#F2F5FA", fg=NAVY, font=(FONT, 9)).grid(row=1, column=0, padx=(12, 6), pady=(0, 10), sticky="w")
        var_rated = tk.StringVar()
        entry_rated = ttk.Entry(form, textvariable=var_rated, width=12, style="App.TEntry")
        entry_rated.grid(row=1, column=1, padx=(0, 14), sticky="w")
        tk.Label(form, text="手动运行阈值(kW)", bg="#F2F5FA", fg=NAVY, font=(FONT, 9)).grid(row=1, column=2, padx=(0, 6), sticky="w")
        var_thr = tk.StringVar()
        entry_thr = ttk.Entry(form, textvariable=var_thr, width=12, style="App.TEntry")
        entry_thr.grid(row=1, column=3, padx=(0, 6), sticky="w")
        tk.Label(form, text="留空表示不启用该项；两项都填时以手动阈值为准", bg="#F2F5FA", fg=TEXT_MUTED, font=(FONT, 8)).grid(row=1, column=4, sticky="w")
        selected_rid: dict[str, str | None] = {"rid": None}

        def set_feedback(text: str, color: str = TEXT_MUTED) -> None:
            var_feedback.set(text)
            label = feedback_state.get("label")
            if label is not None:
                label.configure(fg=color)

        def short_meter_name(rid: str) -> str:
            meter = self.meter_by_row.get(rid) or {}
            name = str(meter.get("meterName") or meter.get("meterId") or "")
            return name if len(name) <= 16 else name[:15] + "…"

        def mark_dirty(*_args) -> None:
            if feedback_state["loading"]:
                return
            feedback_state["sticky_rid"] = None
            set_feedback("输入已修改，尚未保存；请点击右侧「确认保存」。", WARNING)

        def on_select(_e=None):
            sel = tree.selection()
            if not sel:
                return
            rid = str(sel[0])
            selected_rid["rid"] = rid
            m = self.meter_by_row.get(rid) or {}
            ov = overrides.get(rid) or {}
            feedback_state["loading"] = True
            try:
                var_selected.set(f"{m.get('meterName', '')}（{m.get('meterId', '')}）")
                var_rated.set("" if "rated" not in ov else f"{ov['rated']:g}")
                var_thr.set("" if "threshold" not in ov else f"{ov['threshold']:g}")
            finally:
                feedback_state["loading"] = False
            if feedback_state.get("sticky_rid") == rid:
                # A queued <<TreeviewSelect>> follows fill_table() right after
                # saving; keep the explicit save/restore confirmation on screen.
                return
            feedback_state["sticky_rid"] = None
            if ov:
                thr_now, _, _ = service.resolve_threshold(m, overrides)
                set_feedback(f"当前已保存：生效阈值 {thr_now:.3f} kW", SUCCESS)
            else:
                set_feedback("请选择电表并修改阈值，然后点击右侧「确认保存」。", TEXT_MUTED)
        tree.bind("<<TreeviewSelect>>", on_select)

        def parse_optional(text: str, label: str) -> float | None:
            s = text.strip()
            if not s:
                return None
            try:
                val = float(s)
            except ValueError as exc:
                raise ValueError(f"{label}应为数字") from exc
            return val

        def save_selected():
            rid = selected_rid["rid"]
            if not rid:
                messagebox.showwarning("未选择电表", "请先在上表选择要设置的电表。", parent=dlg)
                return
            try:
                rated = parse_optional(var_rated.get(), "手动额定功率")
                thr = parse_optional(var_thr.get(), "手动运行阈值")
                service.validate_override_values(rated, thr)
            except ValueError as exc:
                messagebox.showerror("输入有误", str(exc), parent=dlg)
                return
            if rated is None and thr is None:
                overrides.pop(rid, None)
            else:
                ov: dict[str, float] = {}
                if rated is not None:
                    ov["rated"] = rated
                if thr is not None:
                    ov["threshold"] = thr
                overrides[rid] = ov
            try:
                config.save_overrides(overrides)
            except Exception as exc:  # noqa: BLE001
                messagebox.showerror("保存失败", str(exc), parent=dlg)
                return
            fill_table(rid)
            on_select()
            m = self.meter_by_row.get(rid) or {}
            thr_now, _, manual = service.resolve_threshold(m, overrides)
            name = short_meter_name(rid)
            if manual:
                set_feedback(f"✓ 已保存：{name}，生效阈值 {thr_now:.3f} kW", SUCCESS)
            else:
                set_feedback(f"✓ 已保存：{name}，使用自动阈值 {thr_now:.3f} kW", SUCCESS)
            feedback_state["sticky_rid"] = rid

        def restore_auto():
            rid = selected_rid["rid"]
            if not rid:
                return
            overrides.pop(rid, None)
            try:
                config.save_overrides(overrides)
            except Exception as exc:  # noqa: BLE001
                messagebox.showerror("保存失败", str(exc), parent=dlg)
                return
            var_rated.set("")
            var_thr.set("")
            fill_table(rid)
            on_select()
            m = self.meter_by_row.get(rid) or {}
            thr_now, _, _ = service.resolve_threshold(m, overrides)
            set_feedback(f"✓ 已恢复为自动：{short_meter_name(rid)}，生效阈值 {thr_now:.3f} kW", SUCCESS)
            feedback_state["sticky_rid"] = rid

        ttk.Button(btns, text="恢复所选为自动", style="Secondary.TButton", command=restore_auto).pack(side="left")
        feedback_label = tk.Label(
            btns, textvariable=var_feedback, bg="#FFFFFF", fg=TEXT_MUTED,
            font=(FONT, 9, "bold"), anchor="w", justify="left",
        )
        feedback_label.pack(side="left", padx=(14, 8))
        feedback_state["label"] = feedback_label
        right_btns = tk.Frame(btns, bg="#FFFFFF")
        right_btns.pack(side="right")
        ttk.Button(right_btns, text="关闭", style="Secondary.TButton", command=dlg.destroy).pack(side="left", padx=(0, 8))
        confirm_btn = ttk.Button(right_btns, text="确认保存", style="Primary.TButton", command=save_selected)
        confirm_btn.pack(side="left")
        var_rated.trace_add("write", mark_dirty)
        var_thr.trace_add("write", mark_dirty)
        entry_rated.bind("<Return>", lambda _e: save_selected())
        entry_thr.bind("<Return>", lambda _e: save_selected())
        confirm_btn.focus_set()

    # ---------------------------------------------------------------- generate
    def _generate(self) -> None:
        if self.running:
            return
        if not self.current_project_id:
            messagebox.showwarning("未选择项目", "请先选择左侧项目。", parent=self)
            return
        if not self.checked:
            messagebox.showwarning("未选择电表", "请至少勾选一只电表。", parent=self)
            return
        try:
            start, end = self._read_dates()
        except ValueError as exc:
            messagebox.showerror("日期范围有误", str(exc), parent=self)
            return
        meters = self._selected_meters()
        if not meters:
            messagebox.showwarning("未选择电表", "请勾选当前项目下的电表。", parent=self)
            return
        self._calculate(meters, start, end)

    def _open_periods(self, previous: ReportSnapshot | None = None) -> None:
        if self.running or not self.current_meters:
            return
        from .periods import open_dialog
        selected = self._selected_meters()
        initial = selected[0] if len(selected) == 1 else None

        def submit(meter, spec: PeriodSpec):
            self._calculate([meter], spec.before[0], spec.after[1], spec)

        if previous:
            initial = previous.results[0].meter
        open_dialog(self, self.current_project_name, self.current_meters, initial, submit,
                    previous.periods if previous else None)

    def _calculate(self, meters, start: date, end: date, spec: PeriodSpec | None = None) -> None:
        if self.running:
            return
        if not config.output_dir_configured():
            self._open_output_dir(first_run=True)
            return
        token = config.load_token()
        overrides = config.load_overrides()
        meters = [dict(m) for m in meters]
        self.running = True
        self._update_generate_state()
        self.btn_threshold.configure(state="disabled")
        self._set_progress(0)
        self._set_status("正在检查本地缓存并获取数据…", BLUE)
        project_id = self.current_project_id
        project_name = self.current_project_name

        def progress(stage: str, done: int, total: int, detail: str) -> None:
            self.queue.put(("progress", stage, done, total, detail))

        def worker():
            try:
                if spec is None:
                    results = service.fetch_and_compute(token, meters, start, end, overrides, progress=progress)
                else:
                    from .periods import calculate
                    results = calculate(token, meters[0], spec, progress)
                snapshot = ReportSnapshot(project_id, project_name, start, end, results, spec)
                self.queue.put(("preview", snapshot))
            except Exception as exc:  # noqa: BLE001
                self.queue.put(("error", str(exc)))
            finally:
                self.queue.put(("finished",))

        threading.Thread(target=worker, daemon=True).start()

    def _show_preview(self, snapshot: ReportSnapshot) -> None:
        from .preview import PreviewWindow
        target = snapshot.planned_path()
        window = PreviewWindow(self, snapshot, target, lambda: self._export(window, snapshot, target))
        if snapshot.periods:
            def revise():
                window.close()
                if self.current_project_id != snapshot.project_id:
                    self._fill_projects(select_id=snapshot.project_id)
                    self._show_project(snapshot.project_id)
                self._open_periods(snapshot)
            window.btn_back.configure(command=revise)
        self._set_progress(100)
        self._set_status(f"{snapshot.project_name} · 已完成计算，尚未导出。", BLUE)

    def _export(self, window, snapshot: ReportSnapshot, target: Path) -> None:
        if self.running or not any(result.valid_days for result in snapshot.results):
            return
        overwrite = target.exists()
        if overwrite and not messagebox.askyesno(
            "文件已存在", f"以下报表已存在，是否覆盖？\n{target}", default="no", parent=window
        ):
            return
        self.running = self._exporting = True
        self._update_generate_state()
        window.set_exporting(True)
        self._set_status("正在导出 Excel…", BLUE)

        def worker():
            try:
                snapshot.export(target, overwrite)
                self.queue.put(("exported", window, target))
            except Exception as exc:
                self.queue.put(("export_error", window, str(exc)))
            finally:
                self.queue.put(("finished",))

        threading.Thread(target=worker, daemon=True).start()

    # ------------------------------------------------------------ queue/poll
    def _poll_queue(self) -> None:
        if self._closing:
            return
        try:
            while True:
                item = self.queue.get_nowait()
                kind = item[0]
                if kind == "progress":
                    _, stage, done, total, detail = item
                    if stage == "write":
                        self._set_progress(100)
                        self._set_status(detail, BLUE)
                    else:
                        pct = (done / total * 100) if total else 0
                        self._set_progress(pct)
                        label = "更新目录" if stage == "catalog" else ("获取数据" if stage == "fetch" else "计算")
                        self._set_status(f"{label} {done}/{total} · {detail}" if total else f"{label} · {detail}", BLUE)
                elif kind == "catalog_done":
                    obj = item[1]
                    self.catalog = obj
                    selected = self.current_project_id
                    self._fill_projects(select_id=selected)
                    n_proj, n_meter = len(obj.get("projects", [])), len(obj.get("meters", []))
                    self._set_progress(100)
                    self._set_status(f"目录已更新：{n_proj} 个项目、{n_meter} 只电表", SUCCESS)
                    if selected:
                        self._show_project(selected)
                elif kind == "catalog_error":
                    _, msg, silent = item
                    self._set_progress(100)
                    if self.catalog.get("projects"):
                        self._set_status(f"目录更新失败，继续使用本地目录：{msg}", DANGER if not silent else TEXT_MUTED)
                    else:
                        self._set_status(f"目录更新失败：{msg}", DANGER)
                    if not silent:
                        messagebox.showerror("更新目录失败", msg, parent=self)
                elif kind == "preview":
                    try:
                        self._show_preview(item[1])
                    except Exception as exc:
                        self._set_status("无法显示预览，未导出文件。", DANGER)
                        messagebox.showerror("无法显示预览", str(exc), parent=self)
                elif kind == "exported":
                    _, window, path = item
                    self._set_status(f"导出成功：{path.name}", SUCCESS)
                    window.exported(path)
                elif kind == "export_error":
                    _, window, msg = item
                    self._set_status("导出失败，可在预览窗口重试。", DANGER)
                    window.failed(msg)
                elif kind == "error":
                    msg = item[1]
                    self._set_progress(0)
                    self._set_status("任务失败，请查看提示。", DANGER)
                    messagebox.showerror("操作失败", msg, parent=self)
                elif kind == "finished":
                    self.running = self._exporting = False
                    self._update_generate_state()
                    self.btn_threshold.configure(state="normal" if self.current_meters else "disabled")
        except queue.Empty:
            pass
        except Exception:
            try:
                traceback.print_exc()
            except Exception:
                pass
        self.after(100, self._poll_queue)

    # ---------------------------------------------------------------- system
    @staticmethod
    def _open_path(path: Path) -> None:
        try:
            os.startfile(str(path))  # type: ignore[attr-defined]
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("无法打开", f"无法打开：{path}\n{exc}")

    def _open_output_folder(self, parent: tk.Misc | None = None) -> None:
        try:
            config.OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
            self._open_path(config.OUTPUT_DIR)
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("无法打开输出目录", str(exc), parent=parent or self)

    def _on_close(self) -> None:
        if self._exporting:
            self.bell()
            return
        if self.running:
            if not messagebox.askyesno("任务进行中", "当前任务仍在执行，确定退出吗？", parent=self):
                return
        self._closing = True
        try:
            self.destroy()
        except Exception:
            pass


def run() -> None:
    app = App()
    app.protocol("WM_DELETE_WINDOW", app._on_close)
    app.mainloop()
