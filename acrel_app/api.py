"""Minimal client for the Acrel IoT endpoints used by the assistant."""
from __future__ import annotations

import json
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime
from typing import Any

BASE = "https://iot.acrel.cn/basic/prepayment"
APP_HEADERS = {
    "operationPlatform": "WEB",
    "secretApp": "NjM1MjU5NTM1MzE4MzgwNTQ1",
    "secretKey": "OUdsZVBwSTQ4ZjYzNTI1OTUzNTMxODM4MDU0Ng",
}


class ApiError(RuntimeError):
    pass


def _headers(token: str) -> dict[str, str]:
    return {
        "token": token,
        "browsertime": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "operationPlatform": APP_HEADERS["operationPlatform"],
        "Content-Type": "application/json; charset=utf-8",
        "Accept": "application/json, text/plain, */*",
    }


def request_json(
    method: str,
    path: str,
    token: str,
    *,
    params: dict[str, Any] | None = None,
    body: dict[str, Any] | None = None,
    timeout: float = 60,
    retries: int = 3,
    progress=None,
) -> dict[str, Any]:
    """POST/GET JSON with retries. Never includes the token in error text."""
    url = BASE + path
    if params:
        url += "?" + urllib.parse.urlencode(params)
    data = None if body is None else json.dumps(body, ensure_ascii=False).encode("utf-8")
    last: Exception | None = None
    for attempt in range(1, retries + 1):
        try:
            headers = _headers(token)
            if method.upper() == "POST":
                # The data endpoints need the app signature headers; GET catalog endpoints do not.
                headers.update(
                    {
                        "secretApp": APP_HEADERS["secretApp"],
                        "secretKey": APP_HEADERS["secretKey"],
                    }
                )
            req = urllib.request.Request(
                url, data=data, method=method.upper(), headers=headers
            )
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                raw = resp.read()
            obj = json.loads(raw.decode("utf-8-sig"))
            if str(obj.get("success")) != "1":
                raise ApiError(
                    f"{obj.get('errorMsg') or '接口返回失败'}"
                    f"（success={obj.get('success')}, code={obj.get('errorCode')}）"
                )
            return obj
        except Exception as exc:  # noqa: BLE001 - transport errors are retried uniformly
            last = exc
            if attempt < retries:
                time.sleep(min(8.0, 1.0 * attempt))
    if isinstance(last, ApiError):
        raise last
    if isinstance(last, urllib.error.HTTPError):
        raise ApiError(f"服务暂时不可用（HTTP {last.code}），请稍后重试")
    if isinstance(last, urllib.error.URLError):
        raise ApiError("无法连接安科瑞 IoT 服务，请检查网络后重试")
    raise ApiError(f"取数失败：{type(last).__name__}")


def get_projects(token: str) -> list[dict[str, Any]]:
    obj = request_json("GET", "/project/get_project_by_user", token, timeout=40)
    return [p for p in (obj.get("data") or []) if isinstance(p, dict)]


def get_meters(token: str, project_id: str) -> list[dict[str, Any]]:
    obj = request_json(
        "GET",
        "/meter/get_meter_by_projectId",
        token,
        params={"projectId": str(project_id)},
        timeout=40,
    )
    return [m for m in (obj.get("data") or []) if isinstance(m, dict)]


def fetch_power(token: str, meter_row_id: str, start: str, end: str) -> dict[str, float]:
    """Active power P samples for [start, end] inclusive (5-minute grid)."""
    obj = request_json(
        "POST",
        "/energy/electric_data",
        token,
        body={
            "topIdList": [],
            "meterIdList": [str(meter_row_id)],
            "paramType": "8",
            "startTime": start,
            "endTime": end,
            "paramIdList": None,
            "isExtremum": "",
        },
        timeout=150,
    )
    points: dict[str, float] = {}
    for meter in obj.get("data") or []:
        for series in meter.get("valueList") or []:
            if series.get("Code") != "P":
                continue
            for item in series.get("List") or []:
                value = item.get("Value")
                stamp = item.get("Time")
                if value in ("", None) or not stamp:
                    continue
                try:
                    points[str(stamp)] = float(value)
                except (TypeError, ValueError):
                    continue
            return points
    return points


def fetch_epi_boundary(token: str, meter_row_id: str, stamp: str) -> float | None:
    """Exact 00:00 forward-active-energy reading using a narrow 5-minute query."""
    start = stamp
    end = stamp[:11] + "00:04:59"
    obj = request_json(
        "POST",
        "/energy/electric_data",
        token,
        body={
            "topIdList": [],
            "meterIdList": [str(meter_row_id)],
            "paramType": "22",
            "startTime": start,
            "endTime": end,
            "paramIdList": None,
            "isExtremum": "",
        },
        timeout=40,
    )
    data_list = [x for x in (obj.get("data") or []) if x]
    if not data_list:
        raise ApiError("接口未返回电表 EPI 数据")
    for meter in data_list:
        for series in meter.get("valueList") or []:
            if series.get("Code") != "EPI":
                continue
            for item in series.get("List") or []:
                if item.get("Time") == stamp:
                    value = item.get("Value")
                    if value in ("", None):
                        return None
                    try:
                        return float(value)
                    except (TypeError, ValueError) as exc:
                        raise ApiError("EPI 读数格式异常") from exc
    raise ApiError("接口响应缺少整点 EPI 读数")

