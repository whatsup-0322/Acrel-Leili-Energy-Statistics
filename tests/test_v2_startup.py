"""V2 isolation and startup-cost regression tests."""
from __future__ import annotations

import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

_ROOT = Path(__file__).resolve().parents[1]


class V2StartupTests(unittest.TestCase):
    def test_importing_ui_does_not_load_reporting_or_openpyxl(self):
        code = (
            "import sys; "
            "from acrel_app import config, ui; "
            "assert config.APP_NAME == 'AcrelEnergyAssistantV2'; "
            "assert config.APP_VERSION == '2.1.1'; "
            "assert 'acrel_app.reporting' not in sys.modules, 'reporting loaded at startup'; "
            "assert 'openpyxl' not in sys.modules, 'openpyxl loaded at startup'; "
            "print('LAZY_STARTUP_OK')"
        )
        result = subprocess.run(
            [sys.executable, "-c", code],
            cwd=str(_ROOT),
            capture_output=True,
            text=True,
            timeout=30,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("LAZY_STARTUP_OK", result.stdout)

    def test_v2_settings_and_cache_are_separate_from_v1(self):
        from acrel_app import config

        self.assertEqual(config.APP_NAME, "AcrelEnergyAssistantV2")
        self.assertNotEqual(config.APP_NAME, "AcrelEnergyAssistant")
        env = {
            k: v for k, v in os.environ.items()
            if k not in {"ACREL_APP_DATA", "ACREL_CACHE_DIR"}
        }
        with tempfile.TemporaryDirectory(prefix="acrel_v2_paths_") as td, \
             mock.patch.dict(os.environ, env, clear=True):
            os.environ["APPDATA"] = os.path.join(td, "appdata_base")
            os.environ["LOCALAPPDATA"] = os.path.join(td, "local_base")
            self.assertEqual(
                config.settings_path(),
                Path(td) / "appdata_base" / "AcrelEnergyAssistantV2" / "settings.json",
            )
            self.assertEqual(
                config.cache_dir(),
                Path(td) / "local_base" / "AcrelEnergyAssistantV2" / "cache",
            )
        self.assertIn("V2", config.APP_TITLE)


if __name__ == "__main__":
    unittest.main(verbosity=2)
