"""Regression cases at the software's same-meter export boundary."""
from datetime import date, timedelta
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase, mock

from acrel_app import reporting
from acrel_app.models import PeriodSpec, ReportSnapshot
from acrel_app.service import DailyResult, MeterResult


def sample(before=3, after=2):
    switch = date(2026, 8, 31)
    spec = PeriodSpec(switch, (switch - timedelta(30), switch - timedelta(1)),
                      (switch + timedelta(1), switch + timedelta(30)), (0.75, 0.6))
    results = []
    for interval, count, limit, power in zip((spec.before, spec.after), (before, after),
                                             spec.thresholds, (10, 8)):
        meter = {'meterId': '00000001234567', 'meterName': '测试电表', 'rowId': 'A'}
        days = [DailyResult(interval[0]+timedelta(i), power*10, 10, 240 if i == 0 else 288,
                            120, 240/288 if i == 0 else 1) for i in range(count)]
        results.append(MeterResult(meter, limit, f'手动阈值 {limit:.3f} kW', True, days,
                                   power * 10 * count, 10 * count, avg_work=power if count else None,
                                   low_confidence_days=min(count, 1)))
    return ReportSnapshot('P', '测试项目', spec.before[0], spec.after[1], results, spec)


class PeriodExportTests(TestCase):
    def test_export_resizes_both_bands(self):
        for counts in ((3, 2), (0, 15), (12, 0), (10, 10), (30, 30)):
            with self.subTest(counts=counts), TemporaryDirectory() as tmp:
                report = sample(*counts)
                output = Path(tmp)/'comparison.xlsx'
                report.export(output, False)
                self.assertTrue(output.is_file())
                with self.assertRaises(FileExistsError):
                    report.export(output, False)
                self.assertEqual(list(Path(tmp).iterdir()), [output])

    def test_mixed_meter_or_dates_are_rejected(self):
        with TemporaryDirectory() as tmp:
            report = sample()
            output = Path(tmp)/'comparison.xlsx'
            report.results[1].meter['meterId'] = 'B'
            with self.assertRaisesRegex(ValueError, '电表编号'):
                report.export(output, False)
            with self.assertRaisesRegex(ValueError, '时段'):
                reporting.write_period_workbook(sample().results[::-1], '测试', report.periods, output)
            self.assertFalse(output.exists())

    def test_template_failure_preserves_old_file(self):
        with TemporaryDirectory() as tmp:
            output = Path(tmp)/'existing.txt'
            output.write_text('previous')
            with mock.patch.object(reporting, 'resource_path', return_value=output):
                with self.assertRaisesRegex(RuntimeError, '同表前后对比模板校验失败'):
                    sample().export(output, True)
            self.assertEqual(output.read_text(), 'previous')
            self.assertEqual(list(Path(tmp).iterdir()), [output])
