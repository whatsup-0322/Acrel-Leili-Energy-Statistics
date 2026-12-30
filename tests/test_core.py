"""Offline regression tests for rules, caching, DPAPI and date guards.

Workbook layout is verified separately with the native xlsx_* inspection tools.
Run from the project folder:
    .\\.venv\\Scripts\\python.exe -m unittest discover -s tests -v
"""
from __future__ import annotations

import os
import json
import shutil
import tempfile
import unittest
from datetime import date, datetime, timedelta
from pathlib import Path
from unittest import mock

_ROOT = Path(__file__).resolve().parents[1]
_TEMP = tempfile.mkdtemp(prefix="acrel_core_test_")
os.environ["ACREL_APP_DATA"] = os.path.join(_TEMP, "appdata")
os.environ["ACREL_CACHE_DIR"] = os.path.join(_TEMP, "cache")
os.environ.pop("ACREL_TOKEN", None)

import sys

sys.path.insert(0, str(_ROOT))
from acrel_app import config, service  # noqa: E402


def tearDownModule():
    shutil.rmtree(_TEMP, ignore_errors=True)


class ConfigTests(unittest.TestCase):
    def test_filename_and_generated_date(self):
        cleaned = config.safe_project_filename('测试/项目: A?*"<>|\\')
        self.assertNotRegex(cleaned, r'[<>:"/\\|?*]')
        self.assertIn("测试", cleaned)
        self.assertEqual(config.safe_project_filename(" ... "), "未命名项目")
        out_dir = Path(_TEMP) / "固定输出"
        with mock.patch.object(config, "today", lambda: date(2026, 12, 29)):
            path = config.build_output_path("示例设备有限公司", out_dir)
        self.assertEqual(path.name, "示例设备有限公司-耗电统计-2026-12-29.xlsx")
        self.assertEqual(path.parent, out_dir)
        with mock.patch.object(config, "today", lambda: date(2026, 12, 29)):
            self.assertEqual(config.max_complete_date(), date(2026, 12, 28))

    def test_dpapi_roundtrip_is_not_plaintext(self):
        # Isolated ACREL_APP_DATA above: never touches the real user token.
        secret = "api_userweb_v1:unit-test-only-value"
        config.save_token(secret)
        self.assertEqual(config.load_token(), secret)
        raw = config.token_path().read_bytes()
        self.assertNotIn(b"api_userweb", raw)
        self.assertNotIn(b"unit-test-only", raw)
        config.save_token("")
        self.assertFalse(config.token_path().exists())
        self.assertEqual(config.load_token(), "")

    def test_overrides_roundtrip(self):
        config.save_overrides({"176042": {"threshold": 2.5}, "192261": {"rated": 22.0}})
        loaded = config.load_overrides()
        self.assertEqual(loaded["176042"]["threshold"], 2.5)
        self.assertEqual(loaded["192261"]["rated"], 22.0)

    def test_output_folder_is_portable_and_overridable(self):
        base = Path(_TEMP) / "portable_output_case"
        legacy = base / "legacy"
        desktop = base / "Desktop"
        custom = base / "Custom"
        with mock.patch.dict(os.environ, {"ACREL_OUTPUT_DIR": ""}, clear=False):
            self.assertEqual(
                config.default_output_dir(legacy=legacy, desktop=desktop), desktop / "耗电统计"
            )
        legacy.mkdir(parents=True)
        with mock.patch.dict(os.environ, {"ACREL_OUTPUT_DIR": ""}, clear=False):
            self.assertEqual(
                config.default_output_dir(legacy=legacy, desktop=desktop), legacy
            )
        with mock.patch.dict(os.environ, {"ACREL_OUTPUT_DIR": str(custom)}, clear=False):
            self.assertEqual(
                config.default_output_dir(legacy=legacy, desktop=desktop), custom
            )

    def test_output_folder_is_confirmed_persisted_and_changeable(self):
        base = Path(_TEMP) / "remembered_output_case"
        old_output = config.OUTPUT_DIR
        settings = config.settings_path()
        self.addCleanup(lambda: setattr(config, "OUTPUT_DIR", old_output))
        self.addCleanup(lambda: settings.unlink(missing_ok=True))
        with mock.patch.dict(os.environ, {"ACREL_OUTPUT_DIR": ""}, clear=False):
            settings.unlink(missing_ok=True)
            self.assertFalse(config.output_dir_configured())

            first = base / "报表输出一"
            chosen = config.set_output_dir(first)
            self.assertTrue(first.is_dir())
            self.assertEqual(chosen, first.resolve())
            self.assertEqual(config.OUTPUT_DIR, first.resolve())
            self.assertTrue(config.output_dir_configured())
            self.assertEqual(config.load_output_dir(), first.resolve())
            self.assertEqual(
                config.build_output_path("测试项目", config.OUTPUT_DIR).parent,
                first.resolve(),
            )

            second = base / "报表输出二"
            chosen2 = config.set_output_dir(f"  {second}  ")
            self.assertEqual(chosen2, second.resolve())
            self.assertEqual(config.OUTPUT_DIR, chosen2)
            stored = json.loads(settings.read_text(encoding="utf-8"))
            self.assertEqual(stored, {"output_dir": str(chosen2)})
            self.assertNotIn("耗电统计模板", settings.read_text(encoding="utf-8"))

            not_folder = base / "这是文件.txt"
            not_folder.write_text("x", encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "请选择文件夹"):
                config.set_output_dir(not_folder)
            self.assertEqual(config.OUTPUT_DIR, chosen2)
            with self.assertRaisesRegex(ValueError, "有效的输出文件夹"):
                config.set_output_dir("   ")


class ThresholdTests(unittest.TestCase):
    def test_rating_extraction(self):
        self.assertEqual(service.infer_rating("18.5kw汇川变频48")[0], 18.5)
        self.assertEqual(service.infer_rating("132kw螺杆电机2台")[0], 132.0)
        self.assertEqual(service.infer_rating("200KW注塑机")[0], 200.0)
        self.assertEqual(service.infer_rating("7.5千瓦设备")[0], 7.5)
        self.assertEqual(service.infer_rating("18.5-48")[0], 18.5)
        self.assertIsNone(service.infer_rating("2号水泵")[0])
        self.assertIsNone(service.infer_rating("")[0])

    def test_threshold_five_percent_with_floor(self):
        m = {"rowId": "1", "meterId": "26010101000001", "meterName": "132kw螺杆电机2台"}
        self.assertEqual(service.resolve_threshold(m), (6.6, "自动：132 kW × 5% = 6.600 kW", False))
        low = {"rowId": "2", "meterId": "26010101000002", "meterName": "1.5kw小设备"}
        self.assertEqual(service.resolve_threshold(low)[0], 0.5)
        unnamed = {"rowId": "3", "meterId": "26010101000003", "meterName": "2号泵"}
        self.assertEqual(service.resolve_threshold(unnamed)[0], 0.5)
        self.assertIn("固定下限", service.resolve_threshold(unnamed)[1])

    def test_manual_override_precedence(self):
        m = {"rowId": "1", "meterId": "26010101000001", "meterName": "10kw泵"}
        thr, basis, overridden = service.resolve_threshold(m, {"1": {"rated": 22.0, "threshold": 2.0}})
        self.assertEqual(thr, 2.0)
        self.assertTrue(overridden)
        self.assertIn("手动阈值", basis)
        thr, _, _ = service.resolve_threshold(m, {"1": {"rated": 22.0}})
        self.assertEqual(thr, 1.1)
        thr, _, _ = service.resolve_threshold(m, {"1": {"rated": 6.0}})
        self.assertEqual(thr, 0.5)
        self.assertEqual(service.resolve_threshold(m, {"1": {}})[0], 0.5)
        service.validate_override_values(100000, 100000)
        service.validate_override_values(None, None)
        for bad in (0, -1, 100000.1):
            with self.assertRaises(ValueError):
                service.validate_override_values(bad, None)
            with self.assertRaises(ValueError):
                service.validate_override_values(None, bad)


class TemplateLockTests(unittest.TestCase):
    def test_bundled_template_is_pinned_to_official_workbook(self):
        path = config.verify_template()
        self.assertEqual(
            path.read_bytes(),
            (_ROOT / "assets" / "耗电统计模板_新版.xlsx").read_bytes(),
        )
        self.assertEqual(config.EXPECTED_TEMPLATE_SHA256, "f5c71a453e3628e08ccb5d04e3df78f451fd775b02b500cdaca3d665b3973e05")

    def test_same_meter_template_is_also_pinned(self):
        from acrel_app import reporting

        path = reporting.verify_period_template()
        self.assertEqual(path, _ROOT / "assets" / "耗电统计模板_同表前后对比.xlsx")
        self.assertEqual(reporting.PERIOD_TEMPLATE_SHA256, "a1d4f28756585540ecdc0ed92373a3aa29dafae7c4523840eebc7ed22734770e")

    def test_modified_template_is_rejected(self):
        altered = Path(_TEMP) / "altered_template.xlsx"
        altered.write_bytes(b"not the official template")
        with mock.patch.object(config, "template_path", return_value=altered):
            with self.assertRaisesRegex(RuntimeError, "固定输出模板校验失败"):
                config.verify_template()


class CalculationTests(unittest.TestCase):
    def setUp(self):
        os.environ["ACREL_CACHE_DIR"] = os.path.join(_TEMP, "calc_cache")
        shutil.rmtree(os.environ["ACREL_CACHE_DIR"], ignore_errors=True)
        self.start = date(2026, 12, 1)
        self.end = date(2026, 12, 3)
        self.meter = {
            "projectId": "1", "rowId": "t1", "meterId": "26010101000001",
            "meterName": "10kw 测试泵", "deviceName": "ADW300-IOT",
        }

    def _write(self, kind, d, obj):
        service._write_gz(service._day_path(kind, "t1", d), obj)

    def _write_boundaries(self, values):
        for d, value in values.items():
            self._write("EPI", d, {"stamp": f"{d.isoformat()} 00:00:00", "value": value})

    def _points(self, d, total, above):
        pts = {}
        base = datetime.combine(d, datetime.min.time())
        for i in range(total):
            stamp = (base + timedelta(minutes=5 * i)).strftime("%Y-%m-%d %H:%M:%S")
            pts[stamp] = (3.0 if i < min(3, above) else 2.0) if i < above else 0.1
        return pts

    def test_valid_days_hours_kwh_and_low_confidence(self):
        # Day1: full coverage, 6 above threshold (.5h). Day2: 100 samples, 1
        # above => low confidence but still kept. Day3: valid data, 0 above =>
        # excluded entirely (device not running).
        self._write("P", date(2026, 12, 1), {"points": self._points(date(2026, 12, 1), 288, 6)})
        self._write("P", date(2026, 12, 2), {"points": self._points(date(2026, 12, 2), 100, 1)})
        self._write("P", date(2026, 12, 3), {"points": self._points(date(2026, 12, 3), 288, 0)})
        self._write_boundaries({
            date(2026, 12, 1): 100.0, date(2026, 12, 2): 101.5,
            date(2026, 12, 3): 104.0, date(2026, 12, 4): 108.0,
        })
        [res] = service.compute_results([self.meter], self.start, self.end)
        self.assertEqual(res.threshold, 0.5)
        self.assertEqual(res.valid_days, 2)
        self.assertEqual([x.day for x in res.days], [date(2026, 12, 1), date(2026, 12, 2)])
        self.assertEqual([x.kwh for x in res.days], [1.5, 2.5])
        self.assertEqual([x.hours for x in res.days], [0.5, 0.083])
        self.assertEqual([x.valid_samples for x in res.days], [288, 100])
        self.assertEqual([x.above_samples for x in res.days], [6, 1])
        self.assertEqual(res.low_confidence_days, 1)
        self.assertEqual(res.total_energy, 4.0)
        self.assertEqual(res.total_hours, 0.583)
        self.assertEqual(res.avg_daily, 2.0)
        self.assertAlmostEqual(res.avg_work, 4.0 / 0.583)
        self.assertEqual(res.meter_number, "26010101000001")
        self.assertEqual(res.name, "10kw 测试泵")

    def test_threshold_change_reuses_cached_samples(self):
        self._write("P", date(2026, 12, 1), {"points": self._points(date(2026, 12, 1), 288, 6)})
        self._write_boundaries({date(2026, 12, 1): 100.0, date(2026, 12, 2): 101.5})
        auto = service.compute_results([self.meter], date(2026, 12, 1), date(2026, 12, 1))[0]
        manual = service.compute_results(
            [self.meter], date(2026, 12, 1), date(2026, 12, 1), {"t1": {"threshold": 2.5}}
        )[0]
        self.assertEqual(auto.total_hours, 0.5)
        self.assertEqual(manual.total_hours, 0.25)  # only the 3 samples > 2.5 kW
        self.assertEqual(manual.total_energy, auto.total_energy)
        self.assertEqual(manual.meter_number, "26010101000001")

    def test_missing_epi_or_missing_power_is_not_estimated(self):
        self._write("P", date(2026, 12, 1), {"points": self._points(date(2026, 12, 1), 288, 6)})
        self._write_boundaries({date(2026, 12, 1): 100.0})  # next midnight missing
        [res] = service.compute_results([self.meter], date(2026, 12, 1), date(2026, 12, 1))
        self.assertEqual(res.valid_days, 0)
        self.assertEqual(res.total_energy, 0.0)
        self.assertEqual(res.total_hours, 0.0)
        self.assertIsNone(res.avg_daily)
        self.assertIsNone(res.avg_work)

    def test_all_cached_range_needs_no_token_or_network(self):
        for i in range(3):
            d = date(2026, 12, 1) + timedelta(days=i)
            self._write("P", d, {"points": self._points(d, 288, 6)})
        self._write_boundaries({
            date(2026, 12, 1): 100.0, date(2026, 12, 2): 101.5,
            date(2026, 12, 3): 104.0, date(2026, 12, 4): 108.0,
        })
        with mock.patch.object(service.api, "fetch_power", side_effect=AssertionError("network")), \
             mock.patch.object(service.api, "fetch_epi_boundary", side_effect=AssertionError("network")):
            results = service.fetch_and_compute("", [self.meter], self.start, self.end)
        self.assertEqual(len(results), 1)
        self.assertEqual(results[0].valid_days, 3)
        self.assertEqual(results[0].total_energy, 8.0)

    def test_planner_caps_power_segments_at_thirty_days(self):
        os.environ["ACREL_CACHE_DIR"] = os.path.join(_TEMP, "plan_cache")
        shutil.rmtree(os.environ["ACREL_CACHE_DIR"], ignore_errors=True)
        tasks = service._plan_tasks([self.meter], date(2026, 11, 1), date(2026, 12, 2))
        p_tasks = [t for t in tasks if t[0] == "P"]
        e_tasks = [t for t in tasks if t[0] == "EPI"]
        self.assertEqual(len(p_tasks), 2)
        self.assertEqual((p_tasks[0][2], p_tasks[0][3]), (date(2026, 11, 1), date(2026, 11, 30)))
        self.assertEqual((p_tasks[1][2], p_tasks[1][3]), (date(2026, 12, 1), date(2026, 12, 2)))
        self.assertEqual(len(e_tasks), 33)

    def test_date_guards_and_empty_selection(self):
        meter = self.meter
        with mock.patch.object(config, "today", lambda: date(2026, 12, 29)):
            with self.assertRaisesRegex(ValueError, "开始日期不能晚于结束日期"):
                service.fetch_and_compute("", [meter], self.end, self.start)
            with self.assertRaisesRegex(ValueError, "昨天"):
                service.fetch_and_compute("", [meter], date(2026, 12, 29), date(2026, 12, 29))
            with self.assertRaisesRegex(ValueError, "至少选择"):
                service.fetch_and_compute("", [], self.start, self.end)


class CatalogTests(unittest.TestCase):
    def test_projects_without_meters_are_sorted_last(self):
        catalog = {
            "projects": [
                {"projectId": "1", "projectName": "A 无表"},
                {"projectId": "2", "projectName": "Z 有表"},
                {"projectId": "3", "projectName": "B 有表"},
                {"projectId": "4", "projectName": "A 有表"},
                {"projectId": "5", "projectName": "C 无表"},
            ],
            "meters": [
                {"projectId": "2", "rowId": "21"}, {"projectId": "2", "rowId": "22"},
                {"projectId": "3", "rowId": "31"}, {"projectId": "4", "rowId": "41"},
            ],
        }
        ordered = service.projects_for_display(catalog)
        self.assertEqual(
            [p["projectId"] for p in ordered], ["4", "3", "2", "1", "5"]
        )

    def test_seed_catalog_normalization(self):
        os.environ["ACREL_CACHE_DIR"] = os.path.join(_TEMP, "empty_cache")
        shutil.rmtree(os.environ["ACREL_CACHE_DIR"], ignore_errors=True)
        cat = service.load_catalog()
        self.assertEqual(len(cat["projects"]), 110)
        self.assertEqual(len(cat["meters"]), 154)
        meters = service.project_meters(cat, "17727")
        self.assertEqual(len(meters), 2)
        self.assertTrue(all(str(m["rowId"]) and str(m["meterId"]) for m in cat["meters"]))
        self.assertEqual(len({m["meterId"] for m in cat["meters"]}), 154)
        self.assertEqual(service.display_name({"meterId": "SN1", "meterName": " "}), "SN1")
        self.assertEqual(service.display_name({"meterId": "SN1", "meterName": " 泵 "}), "泵")


if __name__ == "__main__":
    unittest.main(verbosity=2)
