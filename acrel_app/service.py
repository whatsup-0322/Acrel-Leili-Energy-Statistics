"""Catalog, cache, threshold rules and meter-day calculations."""
from __future__ import annotations

import gzip
import json
import math
import os
import re
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Callable

from . import api
from .config import (
    cache_dir,
    catalog_cache_path,
    max_complete_date,
    now_iso,
    seed_catalog_path,
)

EXPECTED_POINTS = 288
STEP_HOURS = 5 / 60
KW_RE = re.compile(r"(\d+(?:\.\d+)?)\s*(?:kw|千瓦)", re.IGNORECASE)
LEADING_DECIMAL_RE = re.compile(r"^\s*(\d+\.\d+)")

ProgressFn = Callable[[str, int, int, str], None]


class DataError(RuntimeError):
    pass


def _emit(progress: ProgressFn | None, stage: str, done: int, total: int, detail: str) -> None:
    if progress:
        progress(stage, done, total, detail)


# ---------------------------------------------------------------------------
# Catalog
# ---------------------------------------------------------------------------
def _normalize_meter(m: dict[str, Any], project_id: str) -> dict[str, Any]:
    return {
        "projectId": str(project_id),
        "rowId": str(m.get("rowId") or m.get("id") or ""),
        "meterId": str(m.get("meterId") or m.get("rowId") or m.get("id") or ""),
        "meterName": str(m.get("meterName") or ""),
        "deviceName": str(m.get("deviceName") or ""),
        "status": m.get("status"),
    }


def load_catalog() -> dict[str, Any]:
    for path in (catalog_cache_path(), seed_catalog_path()):
        try:
            obj = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(obj, dict) and obj.get("projects") is not None:
                project_ids = {str(p.get("projectId")) for p in obj["projects"]}
                meters = []
                for m in obj.get("meters", []):
                    if str(m.get("projectId")) in project_ids and m.get("rowId") and m.get("meterId"):
                        meters.append(_normalize_meter(m, str(m.get("projectId"))))
                obj["projects"] = sorted(
                    obj["projects"], key=lambda p: str(p.get("projectName") or "")
                )
                obj["meters"] = meters
                obj["_source"] = str(path)
                return obj
        except Exception:
            continue
    return {"fetched_at": "", "projects": [], "meters": []}


def save_catalog(obj: dict[str, Any]) -> None:
    dest = catalog_cache_path()
    temp = dest.with_suffix(".tmp")
    temp.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(temp, dest)


def refresh_catalog(token: str, progress: ProgressFn | None = None) -> dict[str, Any]:
    if not token:
        raise api.ApiError("请先在“API 设置”中填写 API Key")
    _emit(progress, "catalog", 0, 1, "正在读取项目列表…")
    raw_projects = api.get_projects(token)
    projects = [
        {
            "projectId": str(p.get("projectId")),
            "projectName": str(p.get("projectName") or f"项目{p.get('projectId')}"),
        }
        for p in raw_projects
        if p.get("projectId") is not None
    ]
    total = len(projects)
    meters: list[dict[str, Any]] = []
    done = 0
    _emit(progress, "catalog", 0, total, f"共 {total} 个项目，正在读取各项目电表…")
    with ThreadPoolExecutor(max_workers=min(6, max(1, total))) as pool:
        futures = {
            pool.submit(api.get_meters, token, p["projectId"]): p for p in projects
        }
        for fut in as_completed(futures):
            p = futures[fut]
            try:
                ms = fut.result()
            except Exception as exc:
                raise api.ApiError(
                    f"读取项目“{p['projectName']}”的电表失败：{exc}"
                ) from exc
            meters.extend(_normalize_meter(m, p["projectId"]) for m in ms)
            done += 1
            _emit(progress, "catalog", done, total, f"正在刷新项目目录 {done}/{total}")
    meter_order = {m["rowId"]: i for i, m in enumerate(meters)}
    obj = {
        "fetched_at": now_iso(),
        "projects": sorted(projects, key=lambda p: p["projectName"]),
        "meters": meters,
    }
    save_catalog(obj)
    obj["_source"] = str(catalog_cache_path())
    _emit(progress, "catalog", total, total, "项目目录已刷新")
    return obj


def project_meters(catalog: dict[str, Any], project_id: str) -> list[dict[str, Any]]:
    return [m for m in catalog.get("meters", []) if str(m.get("projectId")) == str(project_id)]


def projects_for_display(catalog: dict[str, Any]) -> list[dict[str, Any]]:
    """Show projects with at least one meter first; zero-meter projects go last."""
    counts: dict[str, int] = {}
    for m in catalog.get("meters", []):
        pid = str(m.get("projectId"))
        counts[pid] = counts.get(pid, 0) + 1
    return sorted(
        catalog.get("projects", []),
        key=lambda p: (
            counts.get(str(p.get("projectId")), 0) == 0,
            str(p.get("projectName") or f"项目{p.get('projectId')}"),
        ),
    )


def display_name(meter: dict[str, Any]) -> str:
    return (meter.get("meterName") or "").strip() or str(meter.get("meterId") or "")


# ---------------------------------------------------------------------------
# Rat thresholds
# ---------------------------------------------------------------------------
def infer_rating(name: str) -> tuple[float | None, str]:
    matches = KW_RE.findall(name or "")
    if matches:
        return float(matches[-1]), "名称标注的最后一个 kW 数值"
    m = LEADING_DECIMAL_RE.match(name or "")
    if m:
        return float(m.group(1)), "名称首部小数（按 kW 解读）"
    return None, "名称未识别额定功率"


def auto_threshold(meter: dict[str, Any]) -> tuple[float, float | None, str]:
    """Return (effective threshold, inferred rated kW, human readable basis)."""
    rated, basis = infer_rating(str(meter.get("meterName") or ""))
    if rated is None:
        return 0.5, None, "名称未识别额定功率，采用固定下限 0.500 kW"
    thr = round(max(0.5, rated * 0.05), 3)
    if rated * 0.05 < 0.5:
        return thr, rated, f"{baseline_name(basis)}：{rated:g} kW × 5% 低于下限，采用 0.500 kW"
    return thr, rated, f"自动：{rated:g} kW × 5% = {rated * 0.05:.3f} kW"


def baseline_name(text: str) -> str:
    # Keep the short phrase used by the UI; full provenance is not needed in a tooltip.
    return "名称推断额定功率"


def resolve_threshold(
    meter: dict[str, Any], overrides: dict[str, dict[str, float]] | None = None
) -> tuple[float, str, bool]:
    """Effective threshold, basis text and whether the meter is overridden."""
    key = str(meter.get("rowId") or meter.get("meterId"))
    ov = (overrides or {}).get(key) or {}
    manual_thr = ov.get("threshold")
    manual_rated = ov.get("rated")
    if manual_thr is not None:
        return round(float(manual_thr), 3), f"手动阈值 {float(manual_thr):.3f} kW", True
    if manual_rated is not None:
        rated = float(manual_rated)
        thr = round(max(0.5, rated * 0.05), 3)
        if rated * 0.05 < 0.5:
            return thr, f"手动额定 {rated:g} kW × 5% 低于下限，采用 0.500 kW", True
        return thr, f"手动额定 {rated:g} kW × 5% = {rated * 0.05:.3f} kW", True
    thr, _rated, basis = auto_threshold(meter)
    return thr, basis, False


def validate_override_values(rated: float | None, threshold: float | None) -> None:
    if rated is not None and not (0 < rated <= 100000):
        raise ValueError("额定功率应大于 0 且不超过 100000 kW")
    if threshold is not None and not (0 < threshold <= 100000):
        raise ValueError("运行阈值应大于 0 且不超过 100000 kW")


# ---------------------------------------------------------------------------
# Local cache
# ---------------------------------------------------------------------------
def _day_path(kind: str, row_id: str, d: date) -> Path:
    return cache_dir() / "data" / kind / str(row_id) / f"{d.isoformat()}.json.gz"


def _read_gz(path: Path) -> dict[str, Any] | None:
    if not path.exists():
        return None
    try:
        with gzip.open(path, "rb") as f:
            obj = json.loads(f.read().decode("utf-8"))
        return obj if isinstance(obj, dict) else None
    except Exception:
        return None


def _write_gz(path: Path, obj: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_suffix(path.suffix + f".{os.getpid()}.tmp")
    with gzip.open(temp, "wb", compresslevel=6) as f:
        f.write(json.dumps(obj, ensure_ascii=False, separators=(",", ":")).encode("utf-8"))
    os.replace(temp, path)


def _cached_day(kind: str, row_id: str, d: date) -> dict[str, Any] | None:
    return _read_gz(_day_path(kind, row_id, d))


@dataclass
class DailyResult:
    day: date
    kwh: float
    hours: float
    valid_samples: int
    above_samples: int
    coverage: float


@dataclass
class MeterResult:
    meter: dict[str, Any]
    threshold: float
    threshold_basis: str
    override: bool
    days: list[DailyResult] = field(default_factory=list)
    total_energy: float = 0.0
    total_hours: float = 0.0
    avg_daily: float | None = None
    avg_work: float | None = None
    low_confidence_days: int = 0

    @property
    def valid_days(self) -> int:
        return len(self.days)

    @property
    def meter_number(self) -> str:
        return str(self.meter.get("meterId") or "")

    @property
    def name(self) -> str:
        return display_name(self.meter)


def _plan_tasks(
    meters: list[dict[str, Any]], start: date, end: date
) -> list[tuple[str, dict[str, Any], Any, Any]]:
    tasks: list[tuple[str, dict[str, Any], Any, Any]] = []
    for m in meters:
        row_id = str(m["rowId"])
        # P (working time): fetch each contiguous missing block, capped at 30 days.
        cur = start
        while cur <= end:
            if _cached_day("P", row_id, cur) is not None:
                cur += timedelta(days=1)
                continue
            seg_start = cur
            seg_days: list[date] = []
            while (
                cur <= end
                and len(seg_days) < 30
                and _cached_day("P", row_id, cur) is None
            ):
                seg_days.append(cur)
                cur += timedelta(days=1)
            tasks.append(("P", m, seg_start, cur - timedelta(days=1)))
        # EPI boundaries: one exact midnight reading per required boundary date.
        b = start
        while b <= end + timedelta(days=1):
            if _cached_day("EPI", row_id, b) is None:
                tasks.append(("EPI", m, b, None))
            b += timedelta(days=1)
    return tasks


def _run_task(
    task: tuple[str, dict[str, Any], Any, Any], token: str
) -> str:
    kind, meter, a, b = task
    row_id = str(meter["rowId"])
    if kind == "EPI":
        d: date = a
        stamp = f"{d.isoformat()} 00:00:00"
        value = api.fetch_epi_boundary(token, row_id, stamp)
        _write_gz(
            _day_path("EPI", row_id, d),
            {"fetched_at": now_iso(), "stamp": stamp, "value": value},
        )
        return f"{display_name(meter)} · {d.isoformat()} 00:00"
    seg_start: date = a
    seg_end: date = b
    points = api.fetch_power(
        token,
        row_id,
        f"{seg_start.isoformat()} 00:00:00",
        f"{seg_end.isoformat()} 23:59:59",
    )
    wanted = set()
    d = seg_start
    while d <= seg_end:
        wanted.add(d)
        d += timedelta(days=1)
    by_day: dict[date, dict[str, float]] = {d: {} for d in wanted}
    for stamp, value in points.items():
        try:
            d = date.fromisoformat(str(stamp)[:10])
        except ValueError:
            continue
        if d in by_day:
            by_day[d][stamp] = value
    for d, pts in by_day.items():
        _write_gz(
            _day_path("P", row_id, d),
            {"fetched_at": now_iso(), "points": pts},
        )
    return f"{display_name(meter)} · P {seg_start.isoformat()}~{seg_end.isoformat()}"


def fetch_missing_data(
    token: str,
    meters: list[dict[str, Any]],
    start: date,
    end: date,
    progress: ProgressFn | None = None,
    workers: int = 6,
) -> None:
    tasks = _plan_tasks(meters, start, end)
    total = len(tasks)
    if not tasks:
        _emit(progress, "fetch", 0, 0, "数据已在本地缓存，无需重复请求")
        return
    if not token:
        raise api.ApiError("首次取数需要 API Key，请点击右上角“API 设置”填写")
    _emit(progress, "fetch", 0, total, f"正在获取数据（{total} 个请求）…")
    errors: list[str] = []
    done = 0
    with ThreadPoolExecutor(max_workers=min(workers, total)) as pool:
        futures = {pool.submit(_run_task, t, token): t for t in tasks}
        for fut in as_completed(futures):
            done += 1
            try:
                detail = fut.result()
            except Exception as exc:  # noqa: BLE001
                t = futures[fut]
                detail = f"{display_name(t[1])} 获取失败：{exc}"
                errors.append(detail)
            _emit(progress, "fetch", done, total, f"正在获取数据 {done}/{total} · {detail}")
    if errors:
        raise api.ApiError(
            f"有 {len(errors)} 个数据请求失败，已成功的部分已缓存。可稍后重试。\n{errors[0]}"
        )


def compute_results(
    meters: list[dict[str, Any]],
    start: date,
    end: date,
    overrides: dict[str, dict[str, float]] | None = None,
) -> list[MeterResult]:
    results: list[MeterResult] = []
    d_count = (end - start).days + 1
    for m in meters:
        threshold, basis, is_override = resolve_threshold(m, overrides)
        row_id = str(m["rowId"])
        days: list[DailyResult] = []
        low_conf = 0
        for i in range(d_count):
            d = start + timedelta(days=i)
            p_cache = _cached_day("P", row_id, d)
            points = (p_cache or {}).get("points") or {}
            valid = 0
            above = 0
            for stamp, raw_value in points.items():
                if str(stamp)[:10] != d.isoformat():
                    continue
                try:
                    val = float(raw_value)
                except (TypeError, ValueError):
                    continue
                valid += 1
                if val > threshold:
                    above += 1
            coverage = valid / EXPECTED_POINTS
            work_h: float | None = round(above * STEP_HOURS, 3) if valid else None
            epi0 = _cached_day("EPI", row_id, d)
            epi1 = _cached_day("EPI", row_id, d + timedelta(days=1))
            v0 = None if epi0 is None else epi0.get("value")
            v1 = None if epi1 is None else epi1.get("value")
            kwh: float | None = None
            if v0 is not None and v1 is not None:
                kwh = round(float(v1) - float(v0), 3)
            if kwh is None or work_h is None or work_h <= 0:
                continue
            if coverage < 0.9:
                low_conf += 1
            days.append(
                DailyResult(
                    day=d,
                    kwh=kwh,
                    hours=work_h,
                    valid_samples=valid,
                    above_samples=above,
                    coverage=coverage,
                )
            )
        total_energy = round(math.fsum(x.kwh for x in days), 3) if days else 0.0
        total_hours = round(math.fsum(x.hours for x in days), 3) if days else 0.0
        results.append(
            MeterResult(
                meter=m,
                threshold=threshold,
                threshold_basis=basis,
                override=is_override,
                days=days,
                total_energy=total_energy,
                total_hours=total_hours,
                avg_daily=(total_energy / len(days)) if days else None,
                avg_work=(total_energy / total_hours) if total_hours > 0 else None,
                low_confidence_days=low_conf,
            )
        )
    return results


def fetch_and_compute(
    token: str,
    meters: list[dict[str, Any]],
    start: date,
    end: date,
    overrides: dict[str, dict[str, float]] | None = None,
    progress: ProgressFn | None = None,
) -> list[MeterResult]:
    if start > end:
        raise ValueError("开始日期不能晚于结束日期")
    latest = max_complete_date()
    if end > latest:
        raise ValueError(
            f"结束日期最晚只能选择昨天（{latest.isoformat()}）。今天的数据需要次日才完整。"
        )
    if not meters:
        raise ValueError("请至少选择一只电表")
    fetch_missing_data(token, meters, start, end, progress=progress)
    _emit(progress, "compute", 0, len(meters), "数据获取完成，正在计算耗电与工作时间…")
    results: list[MeterResult] = []
    for i, m in enumerate(meters, 1):
        one = compute_results([m], start, end, overrides)
        results.extend(one)
        _emit(progress, "compute", i, len(meters), f"正在计算 {i}/{len(meters)} · {display_name(m)}")
    return results
