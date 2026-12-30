"""Paths, local encrypted settings and small cross-module helpers."""
from __future__ import annotations

import base64
import ctypes
import hashlib
import json
import os
import re
import sys
import tempfile
from ctypes import wintypes
from datetime import date, datetime
from pathlib import Path
from typing import Any

# V2 uses its own settings/cache namespace so using or testing V2 never
# overwrites V1 settings, encrypted credentials, cache or manual overrides.
APP_NAME = "AcrelEnergyAssistantV2"
APP_TITLE = "安科瑞 IoT · 耗电统计助手 V2"
APP_VERSION = "2.1.1"
_LEGACY_OUTPUT_DIR = Path(r"D:\UserData\Desktop\1\耗电统计")
DEFAULT_TOKEN_HINT = "sk-..."
EXPECTED_TEMPLATE_SHA256 = "f5c71a453e3628e08ccb5d04e3df78f451fd775b02b500cdaca3d665b3973e05"


def _known_desktop_dir() -> Path:
    """Return the current user's real Desktop (works with folder redirection)."""
    if os.name == "nt":
        try:
            buf = ctypes.create_unicode_buffer(32768)
            # CSIDL_DESKTOPDIRECTORY (0x0010) follows OneDrive / redirected desktops.
            if ctypes.windll.shell32.SHGetFolderPathW(None, 0x0010, None, 0, buf) == 0 and buf.value:
                return Path(buf.value)
        except Exception:
            pass
    return Path.home() / "Desktop"


def default_output_dir(legacy: Path = _LEGACY_OUTPUT_DIR, desktop: Path | None = None) -> Path:
    """Choose an output folder that works on this PC and on colleagues' PCs.

    Priority: ACREL_OUTPUT_DIR environment override; the previously agreed fixed
    folder when it already exists on this machine; otherwise Desktop/耗电统计.
    """
    env = os.environ.get("ACREL_OUTPUT_DIR", "").strip()
    if env:
        return Path(os.path.expandvars(env)).expanduser()
    if legacy.is_dir():
        return legacy
    return (desktop or _known_desktop_dir()) / "耗电统计"


def settings_path() -> Path:
    return app_data_dir() / "settings.json"


def _read_saved_output_dir() -> Path | None:
    path = settings_path()
    if not path.exists():
        return None
    try:
        obj = json.loads(path.read_text(encoding="utf-8"))
        raw = obj.get("output_dir") if isinstance(obj, dict) else None
        if not isinstance(raw, str) or not raw.strip():
            return None
        return Path(os.path.expandvars(raw.strip())).expanduser()
    except Exception:
        return None


def output_dir_configured() -> bool:
    """Whether the user (or an explicit deployment override) chose an output folder."""
    if os.environ.get("ACREL_OUTPUT_DIR", "").strip():
        return True
    return _read_saved_output_dir() is not None


def load_output_dir() -> Path:
    """Return the active output folder: env override, remembered choice, or default."""
    env = os.environ.get("ACREL_OUTPUT_DIR", "").strip()
    if env:
        return Path(os.path.expandvars(env)).expanduser()
    saved = _read_saved_output_dir()
    return saved if saved is not None else default_output_dir()


def save_output_dir(folder: str | Path) -> Path:
    """Validate/create a writable output folder and remember it for this Windows user.

    The choice is stored in %APPDATA%\\AcrelEnergyAssistantV2\\settings.json. It never
    touches the bundled report template or any existing output files.
    """
    text = str(folder).strip().strip('"')
    if not text:
        raise ValueError("请选择有效的输出文件夹。")
    try:
        target = Path(os.path.expandvars(text)).expanduser().resolve(strict=False)
        if target.exists() and not target.is_dir():
            raise ValueError("所选位置是一个文件，请选择文件夹。")
        target.mkdir(parents=True, exist_ok=True)
        # mkdir(exist_ok=True) succeeds on some read-only folders; verify a real write.
        fd, probe = tempfile.mkstemp(prefix=".acrel_write_check_", dir=str(target))
        os.close(fd)
        os.unlink(probe)
    except ValueError:
        raise
    except OSError as exc:
        raise ValueError(f"无法写入所选文件夹，请换一个有写入权限的位置。\n{exc}") from exc
    path = settings_path()
    temp = path.with_suffix(".tmp")
    try:
        temp.write_text(
            json.dumps({"output_dir": str(target)}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        os.replace(temp, path)
    except OSError as exc:
        try:
            if temp.exists():
                temp.unlink()
        except OSError:
            pass
        raise ValueError(f"无法保存输出目录设置：{exc}") from exc
    return target


def set_output_dir(folder: str | Path) -> Path:
    """Persist a new output folder and make it active for subsequent reports."""
    global OUTPUT_DIR
    target = save_output_dir(folder)
    OUTPUT_DIR = target
    return target


def resource_path(relative: str) -> Path:
    """Resolve a file bundled by PyInstaller or living beside the source tree."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS) / relative
    return Path(__file__).resolve().parent.parent / relative


def app_data_dir() -> Path:
    root = os.environ.get("ACREL_APP_DATA")
    if root:
        p = Path(root)
    else:
        base = os.environ.get("APPDATA") or str(Path.home())
        p = Path(base) / APP_NAME
    p.mkdir(parents=True, exist_ok=True)
    return p


OUTPUT_DIR = load_output_dir()


def cache_dir() -> Path:
    root = os.environ.get("ACREL_CACHE_DIR")
    if root:
        p = Path(root)
    else:
        base = os.environ.get("LOCALAPPDATA") or str(Path.home())
        p = Path(base) / APP_NAME / "cache"
    p.mkdir(parents=True, exist_ok=True)
    return p


def template_path() -> Path:
    return resource_path("assets/耗电统计模板_新版.xlsx")


def verify_template() -> Path:
    """Refuse to generate a report unless the pinned template is byte-identical."""
    path = template_path()
    try:
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
    except OSError as exc:
        raise RuntimeError("无法读取固定输出模板，请重新安装或解压程序。") from exc
    if digest != EXPECTED_TEMPLATE_SHA256:
        raise RuntimeError("固定输出模板校验失败：模板文件被修改或损坏，已停止生成。")
    return path


def seed_catalog_path() -> Path:
    return resource_path("assets/seed_catalog.json")


def app_icon_path() -> Path:
    return resource_path("assets/app.ico")


def catalog_cache_path() -> Path:
    return cache_dir() / "catalog.json"


def overrides_path() -> Path:
    return app_data_dir() / "overrides.json"


def token_path() -> Path:
    return app_data_dir() / "token.dat"


def today() -> date:
    return date.today()


def max_complete_date() -> date:
    """Only yesterday and earlier are complete natural days."""
    return today() - __import__("datetime").timedelta(days=1)


def now_iso() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def safe_project_filename(name: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', " ", name or "未命名项目")
    cleaned = re.sub(r"\s+", " ", cleaned).strip().rstrip(". ")
    return cleaned or "未命名项目"


def build_output_path(project_name: str, output_dir: Path | None = None) -> Path:
    """Project-energy stats-latest date.xlsx (Chinese name per user request)."""
    out = output_dir or OUTPUT_DIR
    stamp = today().isoformat()
    return out / f"{safe_project_filename(project_name)}-耗电统计-{stamp}.xlsx"


# ---------------------------------------------------------------------------
# Windows DPAPI: the API key is encrypted for the current Windows user only.
# ---------------------------------------------------------------------------
class _DataBlob(ctypes.Structure):
    _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]


def _blob(data: bytes) -> tuple[_DataBlob, Any]:
    buffer = ctypes.create_string_buffer(data)
    return _DataBlob(len(data), ctypes.cast(buffer, ctypes.POINTER(ctypes.c_char))), buffer


def _crypt32():
    if os.name != "nt":
        raise RuntimeError("DPAPI 仅支持 Windows")
    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32
    crypt32.CryptProtectData.argtypes = [
        ctypes.POINTER(_DataBlob), wintypes.LPCWSTR, ctypes.POINTER(_DataBlob),
        ctypes.c_void_p, ctypes.c_void_p, wintypes.DWORD, ctypes.POINTER(_DataBlob),
    ]
    crypt32.CryptProtectData.restype = wintypes.BOOL
    crypt32.CryptUnprotectData.argtypes = [
        ctypes.POINTER(_DataBlob), ctypes.POINTER(wintypes.LPWSTR), ctypes.POINTER(_DataBlob),
        ctypes.c_void_p, ctypes.c_void_p, wintypes.DWORD, ctypes.POINTER(_DataBlob),
    ]
    crypt32.CryptUnprotectData.restype = wintypes.BOOL
    kernel32.LocalFree.argtypes = [ctypes.c_void_p]
    kernel32.LocalFree.restype = ctypes.c_void_p
    return crypt32, kernel32


def protect_text(text: str) -> bytes:
    raw = text.encode("utf-8")
    blob_in, keepalive = _blob(raw)
    blob_out = _DataBlob()
    crypt32, kernel32 = _crypt32()
    if not crypt32.CryptProtectData(
        ctypes.byref(blob_in), "AcrelEnergyAssistant-API-Key", None, None, None, 0,
        ctypes.byref(blob_out),
    ):
        raise ctypes.WinError()
    try:
        return ctypes.string_at(blob_out.pbData, blob_out.cbData)
    finally:
        kernel32.LocalFree(blob_out.pbData)


def unprotect_text(raw: bytes) -> str:
    blob_in, keepalive = _blob(raw)
    blob_out = _DataBlob()
    crypt32, kernel32 = _crypt32()
    description = wintypes.LPWSTR()
    if not crypt32.CryptUnprotectData(
        ctypes.byref(blob_in), ctypes.byref(description), None, None, None, 0,
        ctypes.byref(blob_out),
    ):
        raise ctypes.WinError()
    try:
        return ctypes.string_at(blob_out.pbData, blob_out.cbData).decode("utf-8")
    finally:
        kernel32.LocalFree(blob_out.pbData)
        if description:
            kernel32.LocalFree(description)


def load_token() -> str:
    env = os.environ.get("ACREL_TOKEN", "").strip()
    if env:
        return env
    path = token_path()
    if not path.exists():
        return ""
    try:
        return unprotect_text(base64.b64decode(path.read_bytes())).strip()
    except Exception:
        return ""


def save_token(value: str) -> None:
    value = value.strip()
    path = token_path()
    if not value:
        if path.exists():
            path.unlink()
        return
    encrypted = protect_text(value)
    temp = path.with_suffix(".tmp")
    temp.write_bytes(base64.b64encode(encrypted))
    os.replace(temp, path)


def load_overrides() -> dict[str, dict[str, float]]:
    path = overrides_path()
    if not path.exists():
        return {}
    try:
        obj = json.loads(path.read_text(encoding="utf-8"))
        return obj if isinstance(obj, dict) else {}
    except Exception:
        return {}


def save_overrides(data: dict[str, dict[str, float]]) -> None:
    path = overrides_path()
    temp = path.with_suffix(".tmp")
    temp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(temp, path)
