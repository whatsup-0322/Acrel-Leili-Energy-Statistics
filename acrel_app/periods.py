"""Same-meter replacement comparison. Settings apply to one preview only."""
from __future__ import annotations

import tkinter as tk
from datetime import date, timedelta
from tkinter import ttk
from typing import Callable

from . import config, service
from .models import PeriodSpec

PRESETS = (7, 14, 30, 60, 90)
STAGES = ('更换前', '更换后')
ONE_DAY = timedelta(days=1)


def quick_ranges(switch: date, before_days: int, after_days: int):
    if before_days not in PRESETS or after_days not in PRESETS:
        raise ValueError('请选择快捷天数。')
    try:
        return ((switch - timedelta(days=before_days), switch - ONE_DAY),
                (switch + ONE_DAY, switch + timedelta(days=after_days)))
    except OverflowError as exc:
        raise ValueError('切换日超出可计算的日期范围。') from exc


def validate(spec: PeriodSpec) -> None:
    latest = config.max_complete_date()
    for label, (start, end), threshold in zip(STAGES, (spec.before, spec.after), spec.thresholds, strict=True):
        if start > end:
            raise ValueError(f'{label}：开始日期不能晚于结束日期。')
        if end > latest:
            raise ValueError(f'{label}：结束日期不能晚于昨天（{latest}），请调整切换日或时段。')
        if (end - start).days >= 366:
            raise ValueError(f'{label}：每段最多 366 天（含首尾）。')
        if not 0 < threshold <= 100000 or round(threshold, 3) != threshold:
            raise ValueError(f'{label}：阈值应在 0.001 至 100000 kW 之间，最多三位小数。')
    if spec.before[1] >= spec.after[0]:
        raise ValueError('更换前必须早于更换后，两个时段不能重叠。')
    if not spec.before[1] <= spec.switch <= spec.after[0]:
        raise ValueError('切换日须在两段之间，或等于前段结束日或后段开始日。')


def describe(spec: PeriodSpec) -> str:
    owner = '不计入两段'
    if spec.switch == spec.before[1]:
        owner = '计入更换前'
    elif spec.switch == spec.after[0]:
        owner = '计入更换后'
    ranges = [f'{name}  {a} 至 {b}（{(b - a).days + 1} 天）'
              for name, (a, b) in zip(STAGES, (spec.before, spec.after))]
    return f'{ranges[0]}     {ranges[1]}\n切换日 {spec.switch} {owner}。以上为日历天数，实际有效天数以预览为准。'


def calculate(token: str, meter: dict, periods: PeriodSpec,
              progress: service.ProgressFn | None = None) -> list[service.MeterResult]:
    validate(periods)
    if not meter.get('meterId') or not meter.get('rowId'):
        raise ValueError('电表编号或平台记录缺失，请刷新目录后重试。')
    results = []
    # Fetch separately so downtime is never requested. Adjacent ranges reuse
    # their shared midnight boundary from the first call's EPI cache.
    for i, (start, end) in enumerate((periods.before, periods.after)):
        def report(stage, done, total, detail, index=i):
            if progress:
                part = 90 * done // max(total, 1) if stage == 'fetch' else 90 + 10 * done // max(total, 1)
                progress(stage, index * 100 + part, 200, f'{STAGES[index]} · {detail}')

        overrides = {str(meter['rowId']): {'threshold': periods.thresholds[i]}}
        results.extend(service.fetch_and_compute(token, [meter], start, end, overrides, report))
    return results


def _parse_date(value: str, field: str) -> date:
    try:
        parsed = date.fromisoformat(value.strip())
        if parsed.isoformat() == value.strip():
            return parsed
    except ValueError:
        pass
    raise ValueError(f'{field}请填写有效日期，格式为 YYYY-MM-DD。')


def open_dialog(parent: tk.Misc, project_name: str, meters: list[dict], initial_meter: dict | None,
                on_submit: Callable[[dict, PeriodSpec], None], previous: PeriodSpec | None = None) -> tk.Toplevel:
    if not meters:
        raise ValueError('请选择有电表的项目。')
    dlg = tk.Toplevel(parent, bg='white')
    dlg.title('同表前后对比')
    dlg.transient(parent)
    dlg.grab_set()
    dlg.bind('<Escape>', lambda _: dlg.destroy())
    navy, muted, pale = '#16365D', '#54657E', '#F0F5FB'
    font = ('微软雅黑', 10)
    body = tk.Frame(dlg, bg='white')
    body.pack(fill='both', expand=True, padx=22, pady=16)
    body.columnconfigure(1, weight=1)

    def label(frame, text, bold=False, color=navy):
        return tk.Label(frame, text=text, bg=frame['bg'], fg=color,
                        font=(*font, 'bold') if bold else font, anchor='w')

    def row(n, title):
        label(body, title, True).grid(row=n, column=0, sticky='w', padx=(0, 14), pady=6)
        area = tk.Frame(body, bg='white')
        area.grid(row=n, column=1, sticky='ew', pady=5)
        return area

    def entry(frame, var, width=13):
        field = ttk.Entry(frame, textvariable=var, width=width, font=font, style='App.TEntry')
        field.pack(side='left', ipady=3)
        return field

    tk.Label(body, text=f'同表前后对比  ·  {project_name}', anchor='w', bg='white', fg=navy,
             font=('微软雅黑', 14, 'bold'), width=1).grid(row=0, columnspan=2, sticky='ew', pady=(0, 10))
    choices = [f"{m['meterId']}   ·   {m.get('meterName') or '未命名'}" for m in meters]
    picker = ttk.Combobox(row(1, '电表编号'), values=choices, state='readonly', font=font)
    picker.pack(fill='x', ipady=2)
    initial_id = (initial_meter or {}).get('meterId')
    picker.current(next((i for i, m in enumerate(meters) if m['meterId'] == initial_id), 0))
    switch = tk.StringVar(dlg, str(config.max_complete_date() - timedelta(days=30)))
    line = row(2, '切换日')
    entry(line, switch)
    label(line, 'YYYY-MM-DD   ·   快捷模式不计切换当天', color=muted).pack(side='left', padx=12)
    custom = tk.BooleanVar(dlg, False)
    line = row(3, '日期模式')
    for text, value in [('快捷天数', False), ('自定义时段', True)]:
        tk.Radiobutton(line, text=text, variable=custom, value=value, font=font,
                       fg=navy, bg='white', activebackground='white').pack(side='left', padx=(0, 16))
    offsets, dates, quick_boxes, fields, thresholds = [], [], [], [], []
    for i, stage in enumerate(STAGES):
        line = row(4 + i, stage + (' · 基准' if i == 0 else ' · 对比'))
        days = tk.StringVar(dlg, '30')
        offsets.append(days)
        box = ttk.Combobox(line, values=PRESETS, textvariable=days, width=4, font=font, state='readonly')
        box.pack(side='left', ipady=2)
        quick_boxes.append(box)
        label(line, '天').pack(side='left', padx=(4, 16))
        for pos in range(2):
            if pos:
                label(line, '至').pack(side='left', padx=8)
            dates.append(tk.StringVar(dlg))
            fields.append(entry(line, dates[-1]))
    label(body, '自定义时可留出停机日；切换日若计入，只能作为前段末日或后段首日。',
          color=muted).grid(row=6, columnspan=2, sticky='w', pady=(0, 7))
    line = row(7, '运行阈值')
    for stage in STAGES:
        label(line, stage).pack(side='left', padx=(0, 6))
        thresholds.append(tk.StringVar(dlg))
        entry(line, thresholds[-1], 9)
        label(line, 'kW').pack(side='left', padx=(5, 18))
    label(body, '默认采用当前生效值。请分别核对新旧电机，修改仅用于本次对比。',
          color=muted).grid(row=8, columnspan=2, sticky='w', pady=(0, 10))
    summary = tk.Label(body, bg=pale, font=font, height=2, padx=12, pady=10, anchor='w', justify='left')
    summary.grid(row=9, columnspan=2, sticky='ew')
    actions = tk.Frame(body, bg='white')
    actions.grid(row=10, columnspan=2, sticky='ew', pady=(14, 0))
    submit = ttk.Button(actions, text='生成预览', style='Primary.TButton')
    submit.pack(side='right')
    ttk.Button(actions, text='取消', style='Secondary.TButton', command=dlg.destroy).pack(side='right', padx=10)

    def refresh(*_):
        try:
            day = _parse_date(switch.get(), '切换日')
            if custom.get():
                a, b, c, d = [_parse_date(var.get(), field) for var, field in zip(
                    dates, ('前段开始日', '前段结束日', '后段开始日', '后段结束日'))]
            else:
                (a, b), (c, d) = quick_ranges(day, *(int(v.get()) for v in offsets))
                for var, value in zip(dates, (a, b, c, d)):
                    var.set(str(value))
            try:
                values = tuple(float(v.get()) for v in thresholds)
            except ValueError:
                raise ValueError('请分别填写更换前、后的运行阈值（单位 kW）。') from None
            spec = PeriodSpec(day, (a, b), (c, d), values)
            validate(spec)
        except ValueError as exc:
            summary.configure(text=str(exc), fg='#B42318')
            submit.configure(state='disabled')
            return None
        summary.configure(text=describe(spec), fg=navy)
        submit.configure(state='normal')
        return spec

    def change_mode(*_):
        for box in quick_boxes:
            box.configure(state='disabled' if custom.get() else 'readonly')
        for field in fields:
            field.configure(state='normal' if custom.get() else 'readonly')
        refresh()

    def change_meter(_=None):
        value, _, _ = service.resolve_threshold(meters[picker.current()], config.load_overrides())
        for var in thresholds:
            var.set(f'{value:.3f}')

    def finish():
        spec = refresh()
        if spec is not None:
            meter = meters[picker.current()].copy()
            dlg.destroy()
            on_submit(meter, spec)

    change_meter()
    if previous:
        switch.set(str(previous.switch))
        custom.set(True)
        for var, value in zip(dates, (*previous.before, *previous.after)):
            var.set(str(value))
        for var, value in zip(thresholds, previous.thresholds):
            var.set(f'{value:.3f}')
    change_mode()
    picker.bind('<<ComboboxSelected>>', change_meter)
    custom.trace_add('write', change_mode)
    for var in [switch, *thresholds, *offsets]:
        var.trace_add('write', refresh)
    for var in dates:
        var.trace_add('write', lambda *_: refresh() if custom.get() else None)
    submit.configure(command=finish)
    dlg.update_idletasks()
    width, height = max(700, dlg.winfo_reqwidth()), dlg.winfo_reqheight()
    dlg.minsize(width, height)
    x = max(0, (dlg.winfo_screenwidth() - width) // 2)
    y = max(0, (dlg.winfo_screenheight() - height) // 3)
    dlg.geometry(f'{width}x{height}+{x}+{y}')
    return dlg
