"""Application entry point (also used by PyInstaller)."""
from __future__ import annotations

import ctypes
import os
import sys
import traceback

from .config import APP_NAME


def _trace(message: str) -> None:
    """Optional build-time diagnostics; never records business data or secrets."""
    target = os.environ.get("ACREL_STARTUP_TRACE", "")
    if not target:
        return
    try:
        with open(target, "a", encoding="utf-8") as fh:
            fh.write(message + "\n")
    except Exception:
        pass


def _packaged_smoke_test() -> bool:
    """Build a report off-screen to verify bundled assets; used by build QA only."""
    target = os.environ.get("ACREL_SMOKE_OUTPUT", "")
    if not target:
        return False
    from datetime import date, timedelta
    from pathlib import Path

    from . import reporting
    from .service import DailyResult, MeterResult

    start = date(2026, 12, 1)
    def make(row_id, number, name, value):
        days = [DailyResult(start + timedelta(days=i), value + i, 12.5, 288, 150, 1.0) for i in range(12)]
        return MeterResult(
            meter={"rowId": row_id, "meterId": number, "meterName": name, "deviceName": "ADW300-IOT"},
            threshold=0.5, threshold_basis="打包自检", override=False, days=days,
            total_energy=sum(d.kwh for d in days), total_hours=150.0,
            avg_daily=sum(d.kwh for d in days) / 12, avg_work=sum(d.kwh for d in days) / 150.0,
        )

    results = [make("1", "26010101000001", "基准测试电机", 100.0),
               make("2", "26010101000002", "对比测试电机", 90.0)]
    reporting.write_workbook(results, "打包资源自检", start, start + timedelta(days=11), Path(target), overwrite=True)
    period_target = os.environ.get('ACREL_SMOKE_PERIOD_OUTPUT')
    if period_target:
        from .models import PeriodSpec, ReportSnapshot
        switch = start + timedelta(days=12)
        spec = PeriodSpec(switch, (start, switch - timedelta(days=1)),
                          (switch + timedelta(days=1), switch + timedelta(days=12)), (0.5, 0.8))
        results[1].meter = results[0].meter.copy()
        results[1].threshold = 0.8
        for day in results[1].days:
            day.day += timedelta(days=13)
        ReportSnapshot('demo', '打包资源自检', start, spec.after[1], results, spec).export(Path(period_target), True)
    return True


def _enable_dpi_awareness() -> None:
    if os.name != "nt":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def main() -> None:
    _trace("main entered")
    if _packaged_smoke_test():
        return
    _enable_dpi_awareness()
    _trace("dpi enabled")
    try:
        _trace("importing ui")
        from .ui import run
        _trace("ui imported; running")
        run()
    except Exception:
        _trace("caught exception:\n" + traceback.format_exc())
        log_dir = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
        path = os.path.join(log_dir, APP_NAME, "crash.log")
        try:
            os.makedirs(os.path.dirname(path), exist_ok=True)
            with open(path, "a", encoding="utf-8") as f:
                f.write("\n" + "=" * 70 + "\n")
                traceback.print_exc(file=f)
        except Exception:
            pass
        try:
            import tkinter as tk
            from tkinter import messagebox

            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("程序启动失败", f"发生未处理的错误：\n{traceback.format_exc(limit=4)}\n\n日志：{path}")
            root.destroy()
        except Exception:
            pass
        raise


if __name__ == "__main__":
    main()
