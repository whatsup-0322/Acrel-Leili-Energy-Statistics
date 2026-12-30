"""Headless UI integration tests for the output-folder setup workflow."""
from __future__ import annotations

import json
import os
import shutil
import tempfile
import tkinter as tk
import unittest
from pathlib import Path
from tkinter import ttk
from unittest import mock

from acrel_app import config, ui


def _descendants(widget):
    for child in widget.winfo_children():
        yield child
        yield from _descendants(child)


def _button(widget, text):
    for child in _descendants(widget):
        if isinstance(child, ttk.Button) and child.cget("text") == text:
            return child
    raise AssertionError(f"button not found: {text}")


def _entry(widget):
    for child in _descendants(widget):
        if isinstance(child, ttk.Entry):
            return child
    raise AssertionError("entry not found")


class OutputFolderUiTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="acrel_ui_test_"))
        self.old_output = config.OUTPUT_DIR
        self.env = mock.patch.dict(
            os.environ,
            {
                "ACREL_APP_DATA": str(self.tmp / "appdata"),
                "ACREL_CACHE_DIR": str(self.tmp / "cache"),
                "ACREL_OUTPUT_DIR": "",
            },
            clear=False,
        )
        self.env.start()
        os.environ.pop("ACREL_TOKEN", None)
        config.OUTPUT_DIR = self.tmp / "默认输出"
        config.OUTPUT_DIR.mkdir()
        # Suppress the 350 ms startup callback while constructing the window;
        # tests call _initial_load explicitly for deterministic ordering.
        with mock.patch.object(ui.App, "_initial_load", lambda self: None), \
             mock.patch.object(ui.App, "_poll_queue", lambda self: None), \
             mock.patch.object(ui.App, "after", lambda self, ms, fn=None, *a: "after#0"):
            self.app = ui.App()
        self.app.withdraw()
        self.addCleanup(self._cleanup)

    def _cleanup(self):
        try:
            self.app.destroy()
        except Exception:
            pass
        config.OUTPUT_DIR = self.old_output
        self.env.stop()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _dialog(self, title):
        for child in self.app.winfo_children():
            if isinstance(child, tk.Toplevel) and child.title() == title:
                child.update()
                return child
        raise AssertionError(f"dialog not found: {title}")

    def test_first_run_confirms_folder_then_checks_api_key(self):
        self.assertIn("更改输出目录", [b.cget("text") for b in _descendants(self.app) if isinstance(b, ttk.Button)])
        self.assertFalse(config.output_dir_configured())
        self.assertFalse(config.settings_path().exists())
        scheduled = []
        with mock.patch.object(self.app, "_open_settings_first_run") as first_key_prompt, \
             mock.patch.object(self.app, "after", side_effect=lambda ms, fn: scheduled.append((ms, fn))):
            self.app._initial_load()
            self.app.update()
            self.assertIn("首次使用", self.app.var_status.get())
            self.assertFalse(self.app._startup_continued)
            self.assertEqual([ms for ms, _ in scheduled], [250])
            self.app._open_output_dir(first_run=True)
            dlg = self._dialog("确认输出目录")
            entry = _entry(dlg)
            entry.delete(0, "end")
            chosen = self.tmp / "我的耗电报表"
            entry.insert(0, str(chosen))
            _button(dlg, "确认并继续").invoke()
            self.app.update()
            self.assertTrue(chosen.is_dir())
            self.assertTrue(config.output_dir_configured())
            self.assertEqual(config.OUTPUT_DIR, chosen.resolve())
            self.assertEqual(json.loads(config.settings_path().read_text(encoding="utf-8")),
                             {"output_dir": str(chosen.resolve())})
            self.assertIn(str(chosen.resolve()), self.app.lbl_output.cget("text"))
            self.assertTrue(self.app._startup_continued)
            # With no stored key, the next startup step is the API settings prompt.
            self.assertEqual([ms for ms, _ in scheduled], [250, 250])
            self.assertIs(scheduled[-1][1], first_key_prompt)

    def test_change_output_folder_entry_and_persistence(self):
        first = self.tmp / "旧目录"
        config.set_output_dir(first)
        self.app._startup_continued = True
        self.app._refresh_catalog_async = mock.MagicMock()
        self.app._open_output_dir()
        dlg = self._dialog("更改输出目录")
        entry = _entry(dlg)
        entry.delete(0, "end")
        second = self.tmp / "新目录"
        entry.insert(0, str(second))
        _button(dlg, "保存新目录").invoke()
        self.app.update()
        self.assertEqual(config.OUTPUT_DIR, second.resolve())
        self.assertTrue(second.is_dir())
        self.assertIn(str(second.resolve()), self.app.lbl_output.cget("text"))
        self.assertIn("已更新", self.app.var_status.get())
        self.assertEqual(json.loads(config.settings_path().read_text(encoding="utf-8")),
                         {"output_dir": str(second.resolve())})
        # The official template stays pinned and independent of the folder setting.
        self.assertEqual(config.verify_template(), config.template_path())

    def test_invalid_folder_keeps_dialog_and_previous_setting(self):
        first = self.tmp / "原目录"
        config.set_output_dir(first)
        self.app._startup_continued = True
        self.app._open_output_dir()
        dlg = self._dialog("更改输出目录")
        not_folder = self.tmp / "文件.txt"
        not_folder.write_text("not a folder", encoding="utf-8")
        entry = _entry(dlg)
        entry.delete(0, "end")
        entry.insert(0, str(not_folder))
        with mock.patch.object(ui.messagebox, "showerror") as error:
            _button(dlg, "保存新目录").invoke()
            self.app.update()
            error.assert_called_once()
            self.assertIn("请选择文件夹", error.call_args[0][1])
        self.assertEqual(dlg.winfo_exists(), 1)
        self.assertEqual(config.OUTPUT_DIR, first.resolve())

    def test_threshold_dialog_has_visible_confirm_and_saved_feedback(self):
        self.app.deiconify()
        self.app._initial_load()
        self.app._show_project("14640")
        self.assertTrue(self.app.current_meters)
        self.app._startup_continued = True
        self.app._open_thresholds()
        dlg = self._dialog("高级阈值设置")
        self.app.update()
        # Even at the minimum size the confirmation control is inside the
        # dialog and visible; the table area is the only part allowed to scroll.
        dlg.geometry("860x590")
        self.app.update()
        confirm = _button(dlg, "确认保存")
        self.assertEqual(confirm.winfo_ismapped(), 1)
        self.assertGreaterEqual(confirm.winfo_rooty(), dlg.winfo_rooty())
        self.assertLessEqual(
            confirm.winfo_rooty() + confirm.winfo_height(),
            dlg.winfo_rooty() + dlg.winfo_height(),
        )
        tree = next(c for c in _descendants(dlg) if isinstance(c, ttk.Treeview))
        tree.selection_set("187344")
        tree.event_generate("<<TreeviewSelect>>")
        self.app.update()
        entries = [c for c in _descendants(dlg) if isinstance(c, ttk.Entry)]
        entries[1].insert(0, "90")
        self.app.update()
        labels = [c.cget("text") for c in _descendants(dlg) if isinstance(c, tk.Label)]
        self.assertTrue(any("尚未保存" in text for text in labels), labels)
        confirm.invoke()
        self.app.update()
        self.assertEqual(config.load_overrides(), {"187344": {"threshold": 90.0}})
        labels = [c.cget("text") for c in _descendants(dlg) if isinstance(c, tk.Label)]
        self.assertTrue(any("已保存" in text and "110kw" in text and "90.000" in text for text in labels), labels)
        self.assertEqual(float(tree.item("187344", "values")[2]), 90.0)
        self.assertIn("阈值:90", tree.item("187344", "values")[4])
        _button(dlg, "关闭").invoke()
        self.app.update()
        # The saved setting is still there when the dialog is reopened.
        self.app._open_thresholds()
        dlg2 = self._dialog("高级阈值设置")
        tree2 = next(c for c in _descendants(dlg2) if isinstance(c, ttk.Treeview))
        tree2.selection_set("187344")
        tree2.event_generate("<<TreeviewSelect>>")
        self.app.update()
        labels2 = [c.cget("text") for c in _descendants(dlg2) if isinstance(c, tk.Label)]
        self.assertTrue(any("当前已保存" in text and "90.000" in text for text in labels2), labels2)


    def test_preview_export_is_explicit_and_retriable(self):
        from datetime import date
        from acrel_app.models import ReportSnapshot, PeriodSpec
        from acrel_app.preview import PreviewWindow
        from acrel_app.service import DailyResult, MeterResult
        app = self.app
        app.deiconify()
        app._startup_continued = True
        config.set_output_dir(self.tmp / 'reports')
        app._initial_load()
        app._show_project('14640')
        meter = app.current_meters[0]
        app._toggle_meter(str(meter['rowId']))
        day = date(2025, 1, 1)
        result = MeterResult(meter, .5, '测试', False, [DailyResult(day, 12, 1, 288, 12, 1)], 12, 1, 12, 12)
        def run_inline(target, **kw):
            return mock.Mock(start=target)

        with mock.patch.object(ui.threading, 'Thread', side_effect=run_inline), \
             mock.patch.object(app, 'after'), mock.patch.object(ui.service, 'fetch_and_compute', return_value=[result]) as fetch, \
             mock.patch.object(ui.messagebox, 'askyesno', return_value=False) as ask, \
             mock.patch.object(ReportSnapshot, 'export', autospec=True) as write:
            target = config.build_output_path(app.current_project_name)
            target.write_bytes(b'old')
            app._generate()
            app._poll_queue()
            app.update()
            window = next(w for w in app.winfo_children() if isinstance(w, PreviewWindow))
            ask.assert_not_called()
            window.btn_export.invoke()
            ask.assert_called_once()
            write.assert_not_called()
            self.assertEqual(target.read_bytes(), b'old')
            ask.return_value = True
            write.side_effect = [PermissionError('占用'), None]
            window.btn_export.invoke()
            app._poll_queue()
            self.assertIn('占用', window.status['text'])
            window.btn_export.invoke()
            app._poll_queue()
            self.assertIn('已导出', window.status['text'])
            self.assertIs(write.call_args.args[0], window.snapshot)
            fetch.assert_called_once()
            window.close()
            spec = PeriodSpec(date(2025,1,2), (day,day), (date(2025,1,3), date(2025,1,3)), (.5,.75))
            with mock.patch('acrel_app.periods.calculate', return_value=[result, result]):
                app._calculate([meter], day, spec.after[1], spec)
                app._poll_queue()
                app.update()
                window = next(w for w in app.winfo_children() if isinstance(w, PreviewWindow))
                self.assertNotEqual(window.target, target)
                window.btn_back.invoke()
                dlg = self._dialog('同表前后对比')
                self.assertIn('0.750', [w.get() for w in _descendants(dlg) if isinstance(w, ttk.Entry)])
                self.assertEqual(write.call_count, 2)


if __name__ == "__main__":
    unittest.main(verbosity=2)
