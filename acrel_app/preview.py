"""Read-only report preview. The parent alone handles writing files."""
from __future__ import annotations

import os
import tkinter as tk
from decimal import Decimal, ROUND_HALF_UP
from tkinter import messagebox, ttk
from typing import TYPE_CHECKING, Callable

if TYPE_CHECKING:
    from pathlib import Path
    from .models import ReportSnapshot


NAVY, BLUE, MUTED = '#1F3864', '#2F5597', '#52647A'
GREEN, AMBER, RED = '#08705B', '#9B4C00', '#AE2525'
WHITE, TINT = '#FFFFFF', '#F2F5FA'
FONT = '微软雅黑'


def _number(value, places=2):
    if value is None:
        return '—'
    # Match Excel's ROUND for ties, including shutdown hours (24 - hours).
    return f'{Decimal(str(value)).quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP):,f}'


def _table(parent, columns, height):
    frame = tk.Frame(parent, bg=WHITE)
    frame.columnconfigure(0, weight=1)
    frame.rowconfigure(0, weight=1)
    tree = ttk.Treeview(frame, show='headings', columns=[c[0] for c in columns],
                        height=height, selectmode='browse', style='App.Treeview')
    for key, label, width, anchor in columns:
        tree.heading(key, text=label)
        tree.column(key, anchor=anchor, width=width, minwidth=width)
    for axis, side, row, col in [('x', 'horizontal', 1, 0), ('y', 'vertical', 0, 1)]:
        bar = ttk.Scrollbar(frame, orient=side, command=getattr(tree, axis + 'view'))
        tree.configure(**{axis + 'scrollcommand': bar.set})
        bar.grid(row=row, column=col, sticky='nsew')
    tree.grid(row=0, column=0, sticky='nsew')
    tree.tag_configure('odd', background='#F6F9FC')
    tree.tag_configure('warn', foreground=AMBER, background='#FFF4E3')
    tree.tag_configure('empty', foreground=RED, background='#FFF0F0')
    return frame, tree


class PreviewWindow(tk.Toplevel):
    def __init__(self, parent, snapshot: ReportSnapshot, target: Path, on_export: Callable[[], None]):
        super().__init__(parent)
        self.snapshot, self.target = snapshot, target
        self._busy = self._saved = False
        self._has_data = any(r.valid_days for r in snapshot.results)
        self.title(f'报表预览 · {snapshot.project_name}')
        self.transient(parent)
        self.configure(bg=WHITE)
        self.minsize(780, 540)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = min(1100, sw - 48), min(750, sh - 90)
        self.geometry(f'{w}x{h}+{max(0, (sw-w)//2)}+{max(0, (sh-h)//3)}')
        self.protocol('WM_DELETE_WINDOW', self.close)
        self.bind('<Escape>', lambda e: self.close())
        self._header()
        self._footer(on_export)
        self._content()
        self.grab_set()
        self.btn_back.focus_set()

    def _header(self):
        s = self.snapshot
        count = len(s.results)
        band = tk.Frame(self, bg=NAVY, padx=18, pady=10)
        band.pack(fill='x')
        band.columnconfigure(0, weight=1)
        if count == 2:
            rate = s.saving_rate
            text = '—' if rate is None else f'{_number(rate * 100)}%'
            tk.Label(band, text='节电率  ' + text, font=(FONT, 15, 'bold'), bg=NAVY,
                     fg='#FFE1A7' if rate is not None and rate < 0 else WHITE).grid(row=0, column=1, rowspan=2)
        tk.Label(band, text=s.project_name, width=1, anchor='w', font=(FONT, 15, 'bold'),
                 bg=NAVY, fg=WHITE).grid(row=0, column=0, sticky='ew')
        if s.periods:
            info = f'同表前后对比   ·   电表编号 {s.results[0].meter_number}   ·   切换日 {s.periods.switch}'
        else:
            mode = {1: '单表明细', 2: '双表对比'}.get(count, f'项目总览   ·   {count} 只电表')
            info = f'{mode}   ·   {s.start} 至 {s.end}'
        tk.Label(band, text=info, fg='#D6E8FF', bg=NAVY, font=(FONT, 10)).grid(row=1, column=0, sticky='w')

    def _footer(self, on_export):
        bar = tk.Frame(self, bg=TINT, padx=15, pady=10)
        bar.pack(side='bottom', fill='x')
        self.btn_export = ttk.Button(bar, text='导出 Excel', style='Primary.TButton', command=on_export)
        self.btn_export.pack(side='right')
        self.btn_back = ttk.Button(bar, text='返回修改', style='Secondary.TButton', command=self.close)
        self.btn_back.pack(side='right', padx=8)
        self._open_buttons = tk.Frame(bar, bg=TINT)
        for text, is_dir in [('打开报表', False), ('打开文件夹', True)]:
            ttk.Button(self._open_buttons, text=text, style='Secondary.TButton',
                       command=lambda folder=is_dir: self._open(folder)).pack(side='left', padx=3)
        self.status = tk.Label(bar, bg=TINT, font=(FONT, 10, 'bold'), anchor='w', justify='left')
        self.status.pack(fill='x')
        self.status.bind('<Configure>', lambda e: self.status.configure(wraplength=max(100, e.width - 5)))
        self.path = ttk.Entry(bar, width=1, state='readonly')
        self.path.pack(fill='x', pady=(3, 0))
        self._path_text = tk.StringVar(self, value=str(self.target))
        self.path.configure(textvariable=self._path_text)
        self.set_exporting(False)

    def _content(self):
        s = self.snapshot
        count = len(s.results)
        area = tk.Frame(self, bg=WHITE)
        area.pack(fill='both', expand=True, padx=16, pady=10)
        area.columnconfigure(0, weight=1)
        area.rowconfigure(3, weight=1)
        title = '阶段汇总' if s.periods else '电表汇总'
        if count > 1:
            title += '    ·    点选一行查看每日明细'
        tk.Label(area, text=title, bg=WHITE, fg=BLUE, font=(FONT, 10, 'bold')).grid(row=0, sticky='w', pady=(0, 6))
        summary, self.summary = _table(area, [
            ('role', '阶段' if s.periods else '顺序', 72, 'center'),
            ('name', '统计区间' if s.periods else '设备名称', 185 if s.periods else 145, 'w'),
            ('days', '有效/日历天', 92, 'center'), ('energy', '耗电(kWh)', 108, 'e'),
            ('hours', '工作(h)', 88, 'e'), ('avg', '小时均耗(kWh/h)', 128, 'e'),
            ('threshold', '阈值(kW)', 88, 'e'), ('quality', '数据核对', 124, 'center'),
            ('id', '电表编号', 145, 'center'), ('daily', '日均(kWh)', 105, 'e'),
        ], min(count, 4))
        summary.grid(row=1, sticky='ew')
        for i, r in enumerate(s.results):
            if s.periods:
                start, end = (s.periods.before, s.periods.after)[i]
                role = ('更换前', '更换后')[i]
                name = f'{start} 至 {end}'
            else:
                start, end = s.start, s.end
                role = ('基准', '对比')[i] if count == 2 else str(i + 1)
                name = r.name
            tag, quality = ('odd' if i % 2 else '', '正常')
            if not r.valid_days:
                tag, quality = 'empty', '无有效运行数据'
            elif r.low_confidence_days:
                tag, quality = 'warn', f'低可信度 {r.low_confidence_days} 天'
            self.summary.insert('', 'end', iid=str(i), tags=(tag,), values=(
                role, name, f'{r.valid_days} / {(end-start).days+1}',
                _number(r.total_energy if r.valid_days else None), _number(r.total_hours if r.valid_days else None),
                _number(r.avg_work), _number(r.threshold, 3), quality, r.meter_number, _number(r.avg_daily)))
        self.caption = tk.Label(area, bg=WHITE, fg=NAVY, font=(FONT, 10, 'bold'), anchor='w', width=1)
        self.caption.grid(row=2, sticky='ew', pady=(10, 6))
        details, self.details = _table(area, [
            ('date', '日期', 110, 'center'), ('energy', '耗电(kWh)', 110, 'e'),
            ('hours', '工作(h)', 90, 'e'), ('idle', '停机(h)', 90, 'e'),
            ('avg', '小时均耗(kWh/h)', 135, 'e'), ('coverage', '功率覆盖率', 115, 'center'),
        ], 6)
        details.grid(row=3, sticky='nsew')
        tk.Label(area, text='仅列有效运行日。橙色行：功率采样覆盖率不足 90%，请核对。小时均耗 = 总耗电 ÷ 总工作时间。',
                 bg=WHITE, fg=MUTED, font=(FONT, 9)).grid(row=4, sticky='w', pady=(6, 0))
        self.summary.bind('<<TreeviewSelect>>', self._show_detail)
        self.summary.selection_set('0')
        self.summary.focus('0')

    def _show_detail(self, event):
        selection = self.summary.selection()
        if not selection:
            return
        r = self.snapshot.results[int(selection[0])]
        self.details.delete(*self.details.get_children())
        self.details.yview_moveto(0)
        info = f'{r.name}   ·   {r.meter_number}   ·   {r.threshold_basis}'
        if not r.valid_days:
            info = '无有效运行数据（缺少数据或未运行）   ·   ' + info
        self.caption.configure(text=info, fg=NAVY if r.valid_days else RED)
        for i, d in enumerate(r.days):
            tag = 'warn' if d.coverage < .9 else ('odd' if i % 2 else '')
            self.details.insert('', 'end', tags=(tag,), values=(
                d.day.isoformat(), _number(d.kwh, 3), _number(d.hours, 3),
                _number(Decimal(24) - Decimal(str(d.hours))), _number(d.kwh / d.hours, 3),
                f'{_number(d.coverage * 100, 1)}%'))

    def set_exporting(self, busy: bool):
        self._busy = busy
        enabled = self._has_data and not busy and not self._saved
        self.btn_export.configure(state='normal' if enabled else 'disabled')
        self.btn_back.configure(state='disabled' if busy else 'normal')
        if busy:
            self.status.configure(text='正在导出，请稍候…', fg=BLUE)
        elif not self._has_data:
            self.status.configure(text='无有效运行数据，请返回调整日期或阈值。', fg=RED)
        elif not self._saved:
            self.status.configure(text='尚未导出   ·   计划保存位置', fg=MUTED)

    def exported(self, path: Path):
        self._saved = True
        self.target = path
        self._path_text.set(str(path))
        self.set_exporting(False)
        self.status.configure(text='✓ 已导出', fg=GREEN)
        self.btn_export.pack_forget()
        self.btn_back.configure(text='关闭', command=self.close)
        self._open_buttons.pack(side='right', before=self.status)

    def failed(self, message: str):
        self.set_exporting(False)
        self.status.configure(text='导出失败，可重试：' + message, fg=RED)

    def _open(self, folder):
        try:
            os.startfile(str(self.target.parent if folder else self.target))
        except OSError as exc:
            messagebox.showerror('打开失败', str(exc), parent=self)

    def close(self):
        if not self._busy:
            self.destroy()
