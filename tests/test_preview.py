"""Preview-only interactions with synthetic results and no Excel runtime."""
from datetime import date, timedelta
from pathlib import Path
import tempfile
import tkinter as tk
import unittest
from unittest.mock import Mock, patch

from acrel_app.models import PeriodSpec, ReportSnapshot
from acrel_app.preview import PreviewWindow
from acrel_app.service import DailyResult, MeterResult
from acrel_app.ui import App


DAY = date(2026, 1, 1)


def result(number, energy=100, count=1, start=DAY):
    meter = {'meterId': number, 'meterName': '示例电机'}
    rows = [DailyResult(start + timedelta(days=i), energy, 10, 288, 120, 1.0) for i in range(count)]
    return MeterResult(meter, .5, '自动阈值', False, rows, energy * count, 10 * count,
                       energy if count else None, energy / 10 if count else None)


class PreviewTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.path = Path(temp.name) / '报表.xlsx'
        self.on_export = Mock()
        with patch.object(App, 'after', return_value='after#0'):
            self.root = App()
        self.addCleanup(self.root.destroy)
        self.root.update()

    def preview(self, results, periods=None):
        shot = ReportSnapshot('1', '示例项目', DAY, DAY + timedelta(days=365), results, periods)
        w = PreviewWindow(self.root, shot, self.path, self.on_export)
        w.geometry('780x540')
        self.root.update()
        self.assertEqual(self.root.grab_current(), w)
        self.assertTrue(w.btn_export.winfo_ismapped())
        self.assertLessEqual(w.btn_export.winfo_rootx() + w.btn_export.winfo_width(),
                             w.winfo_rootx() + w.winfo_width())
        self.assertGreater(w.details.winfo_height(), 40)
        self.on_export.assert_not_called()
        return w

    def test_close_does_not_export(self):
        w = self.preview([result('1')])
        self.assertEqual(w.summary.set('0', 'avg'), '10.00')
        w.btn_back.invoke()
        self.assertFalse(w.winfo_exists())
        self.assertIsNone(self.root.grab_current())
        self.on_export.assert_not_called()
        self.assertFalse(self.path.exists())

    def test_busy_retry_and_open_only_after_success(self):
        w = self.preview([result('1'), result('2', 80)])
        self.assertAlmostEqual(w.snapshot.saving_rate, .2)
        self.assertEqual(w.summary.set('0', 'role'), '基准')
        self.assertEqual(w.summary.set('1', 'role'), '对比')
        w.btn_export.invoke()
        w.set_exporting(True)
        w.btn_export.invoke()
        w.close()
        self.on_export.assert_called_once_with()
        self.assertTrue(w.winfo_exists())
        w.failed('文件被占用')
        self.assertIn('文件被占用', w.status.cget('text'))
        w.btn_export.invoke()
        self.assertEqual(self.on_export.call_count, 2)
        with patch('acrel_app.preview.os.startfile', create=True) as opened:
            w.exported(self.path)
            self.root.update()
            opened.assert_not_called()
            self.assertFalse(w.btn_export.winfo_ismapped())
            self.assertTrue(w._open_buttons.winfo_ismapped())
            for button in w._open_buttons.winfo_children():
                button.invoke()
            self.assertEqual([x.args[0] for x in opened.call_args_list], [str(self.path), str(self.path.parent)])
        w.close()

    def test_all_empty_disables_export(self):
        w = self.preview([result('1', count=0)])
        self.assertIn('无有效', w.status.cget('text'))
        self.assertEqual(w.summary.set('0', 'energy'), '—')
        w.btn_export.invoke()
        self.on_export.assert_not_called()

    def test_long_detail_switch_and_warning(self):
        items = [result(str(i), count=366 if i == 0 else 0) for i in range(25)]
        items[-1] = result('24')
        items[-1].days[0].coverage = .8
        items[-1].low_confidence_days = 1
        w = self.preview(items)
        self.assertEqual(len(w.details.get_children()), 366)
        self.assertFalse(w.btn_export.instate(['disabled']))
        w.summary.selection_set('1')
        self.root.update()
        self.assertFalse(w.details.get_children())
        w.summary.selection_set('24')
        self.root.update()
        self.assertIn('低可信度', w.summary.set('24', 'quality'))
        self.assertEqual(w.details.set(w.details.get_children()[0], 'coverage'), '80.0%')

    def test_same_meter_two_periods(self):
        second = DAY + timedelta(days=2)
        periods = PeriodSpec(DAY + timedelta(days=1), (DAY, DAY), (second, second), (.5, .75))
        new = result('1', 80, start=second)
        new.threshold = .75
        w = self.preview([result('1'), new], periods)
        self.assertEqual(w.summary.set('0', 'role'), '更换前')
        self.assertEqual(w.summary.set('1', 'role'), '更换后')
        self.assertEqual(w.summary.set('1', 'threshold'), '0.750')
        w.summary.selection_set('1')
        self.root.update()
        row = w.details.get_children()[0]
        self.assertEqual(w.details.set(row, 'date'), second.isoformat())
        self.assertEqual(w.details.set(row, 'avg'), '8.000')
