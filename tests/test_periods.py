"""Replacement-period boundaries, real cache calculations and Tk interactions."""
import os
import tempfile
import tkinter as tk
import unittest
from dataclasses import replace
from datetime import date, timedelta
from tkinter import ttk
from unittest.mock import Mock, patch

from acrel_app import config, periods, service
from acrel_app.models import PeriodSpec


SWITCH = date(2024, 8, 31)
DAY = timedelta(days=1)
SPEC = PeriodSpec(SWITCH, *periods.quick_ranges(SWITCH, 30, 30), (0.5, 1.0))
METER = {'rowId': '17', 'meterId': '100001', 'meterName': '风机 15kW'}


class PeriodTests(unittest.TestCase):
    def test_shortcuts_and_custom_gaps(self):
        self.assertEqual(SPEC.before, (date(2024, 8, 1), date(2024, 8, 30)))
        self.assertEqual(SPEC.after, (date(2024, 9, 1), date(2024, 9, 30)))
        self.assertIn('不计入两段', periods.describe(SPEC))
        for count in (7, 14, 30, 60, 90):
            before, after = periods.quick_ranges(SWITCH, 30, count)
            self.assertEqual(before, SPEC.before)
            self.assertEqual(after, (SWITCH + DAY, SWITCH + count * DAY))
        for spec, owner in [
            (replace(SPEC, before=(SWITCH - 365 * DAY, SWITCH)), '计入更换前'),
            (replace(SPEC, after=(SWITCH, SWITCH)), '计入更换后'),
            (replace(SPEC, after=(SWITCH + 10 * DAY, SWITCH + 11 * DAY)), '不计入两段'),
        ]:
            periods.validate(spec)
            self.assertIn(owner, periods.describe(spec))

    def test_invalid_ranges_and_thresholds_rejected_before_fetch(self):
        cases = [
            (dict(before=(SWITCH, SWITCH - DAY)), '开始日期'),
            (dict(after=(SWITCH, config.max_complete_date() + DAY)), '昨天'),
            (dict(before=(SWITCH - 366 * DAY, SWITCH)), '366'),
            (dict(before=(SWITCH, SWITCH), after=(SWITCH, SWITCH)), '重叠'),
            (dict(switch=SWITCH + 2 * DAY), '切换日'),
            (dict(switch=SWITCH - 2 * DAY), '切换日'),
        ]
        cases += [(dict(thresholds=(0.5, n)), '阈值') for n in (float('nan'), float('inf'), 0.0001, 0, -1, 100001)]
        with patch.object(service, 'fetch_and_compute') as fetch:
            for changes, error in cases:
                with self.subTest(changes=changes), self.assertRaisesRegex(ValueError, error):
                    periods.calculate('', METER, replace(SPEC, **changes))
            fetch.assert_not_called()

    def test_disjoint_cache_and_stage_specific_thresholds(self):
        a, b = SWITCH - 3 * DAY, SWITCH + 3 * DAY
        spec = replace(SPEC, before=(a, a), after=(b, b))
        with tempfile.TemporaryDirectory() as tmp, patch.dict(os.environ, {'ACREL_CACHE_DIR': tmp}), \
             patch.object(service.api, 'fetch_power') as power, patch.object(service.api, 'fetch_epi_boundary') as epi:
            power.side_effect = lambda token, rid, start, end: {
                f'{start[:10]} 00:{i * 5:02d}:00': v for i, v in enumerate([0.5, 1, 1.5, 2])}
            epi.side_effect = lambda token, rid, stamp: date.fromisoformat(stamp[:10]).toordinal() * 2
            progress = Mock()
            first, last = periods.calculate('demo', METER, spec, progress)
            self.assertEqual(progress.call_args.args[1:3], (200, 200))
            self.assertEqual({c.args[2][:10] for c in power.call_args_list}, {str(a), str(b)})
            self.assertTrue(all(c.args[1] == '17' for c in power.call_args_list + epi.call_args_list))
            self.assertEqual((first.total_energy, last.total_energy), (2, 2))
            self.assertEqual((first.total_hours, last.total_hours), (0.25, 0.167))
            self.assertEqual((first.low_confidence_days, last.low_confidence_days), (1, 1))
            self.assertEqual(first.avg_work, 8)
            for thresholds, counts in [((0.5, 2), [1, 0]), ((3, 3), [0, 0])]:
                results = periods.calculate('', METER, replace(spec, thresholds=thresholds))
                self.assertEqual([r.valid_days for r in results], counts)
                self.assertIsNone(results[1].avg_work)
            self.assertEqual((power.call_count, epi.call_count), (2, 4))


def descendants(frame):
    for child in frame.winfo_children():
        yield child
        yield from descendants(child)


class DialogTests(unittest.TestCase):
    def test_meter_switch_invalid_dates_submit_and_cancel(self):
        root = tk.Tk()
        self.addCleanup(root.destroy)
        root.tk.call('tk', 'scaling', 96 / 72)
        root.geometry('120x80')
        root.update()
        callback = Mock()
        other = dict(METER, rowId='21', meterId='100002')
        with patch.object(config, 'load_overrides', return_value={'17': {'threshold': 1.25}}), \
             patch.object(config, 'save_overrides') as save:
            dlg = periods.open_dialog(root, '演示项目', [METER, other], other, callback)
            root.update()
            controls = list(descendants(dlg))
            boxes = [w for w in controls if isinstance(w, ttk.Combobox)]
            fields = [w for w in controls if type(w) is ttk.Entry]
            buttons = {w['text']: w for w in controls if isinstance(w, (ttk.Button, tk.Radiobutton))}
            submit = buttons['生成预览']
            self.assertTrue(submit.winfo_ismapped())
            self.assertLessEqual(submit.winfo_rooty() + submit.winfo_height(), dlg.winfo_rooty() + dlg.winfo_height())
            self.assertIn('100002', boxes[0].get())
            self.assertEqual(fields[-1].get(), '0.750')
            boxes[0].current(0)
            boxes[0].event_generate('<<ComboboxSelected>>')
            root.update()
            self.assertEqual(fields[-2].get(), '1.250')
            fields[0].delete(0, 'end')
            fields[0].insert(0, '2024-02-31')
            self.assertTrue(submit.instate(['disabled']))
            fields[0].delete(0, 'end')
            fields[0].insert(0, str(SWITCH))
            boxes[1].current(0)
            self.assertEqual(fields[1].get(), str(SWITCH - 7 * DAY))
            buttons['自定义时段'].invoke()
            fields[3].delete(0, 'end')
            fields[3].insert(0, str(SWITCH - DAY))
            submit.invoke()
            callback.assert_not_called()
            fields[3].delete(0, 'end')
            fields[3].insert(0, str(SWITCH))
            fields[-1].delete(0, 'end')
            fields[-1].insert(0, '2.5')
            submit.invoke()
            callback.assert_called_once_with(METER, PeriodSpec(SWITCH, (SWITCH - 7 * DAY, SWITCH - DAY),
                                                             (SWITCH, SPEC.after[1]), (1.25, 2.5)))
            dlg = periods.open_dialog(root, '演示项目', [METER], None, callback)
            next(w for w in descendants(dlg) if isinstance(w, ttk.Button) and w['text'] == '取消').invoke()
            self.assertFalse(dlg.winfo_exists())
            callback.assert_called_once()
            save.assert_not_called()
