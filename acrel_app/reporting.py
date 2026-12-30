"""Workbook generation following the two supplied blue confirmation layouts."""
from __future__ import annotations

import copy
import hashlib
import math
import os
import re
import unicodedata
import uuid
from datetime import date, datetime
from pathlib import Path
from typing import TYPE_CHECKING, Callable, Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .config import resource_path, today, verify_template
from .service import MeterResult

if TYPE_CHECKING:
    from .models import PeriodSpec

PERIOD_TEMPLATE_SHA256 = "a1d4f28756585540ecdc0ed92373a3aa29dafae7c4523840eebc7ed22734770e"

FONT_NAME = "微软雅黑"
NAVY = "1F3864"
BLUE = "2F5597"
MID_BLUE = "D9E2F3"
HEAD_BLUE = "BDD7EE"
PALE_BLUE = "F2F5FA"
BORDER_BLUE = "9DB2D0"
LIGHT_BORDER = "B4C6E7"


def _fill(color: str) -> PatternFill:
    return PatternFill("solid", fgColor=color)


def _side(color: str = BORDER_BLUE, style: str = "thin") -> Side:
    return Side(style=style, color=color)


def _border(color: str = BORDER_BLUE) -> Border:
    s = _side(color)
    return Border(left=s, right=s, top=s, bottom=s)


def _font(size: float = 11, bold: bool = False, color: str = NAVY) -> Font:
    return Font(name=FONT_NAME, size=size, bold=bold, color=color)


def _align(
    horizontal: str = "center",
    vertical: str = "center",
    *,
    wrap: bool = False,
    indent: int = 0,
) -> Alignment:
    return Alignment(
        horizontal=horizontal, vertical=vertical, wrap_text=wrap, indent=indent
    )


def _display_width(text: str) -> int:
    total = 0
    for ch in str(text or ""):
        total += 2 if unicodedata.east_asian_width(ch) in ("W", "F", "A") else 1
    return total


def _lines_for(text: str, width_chars: float) -> int:
    if not text:
        return 1
    lines = 0
    for part in str(text).split("\n"):
        lines += max(1, math.ceil(_display_width(part) / max(1.0, width_chars)))
    return max(1, lines)


def _apply(
    cell,
    value=None,
    *,
    font: Font | None = None,
    fill: PatternFill | None = None,
    border: Border | None = None,
    align: Alignment | None = None,
    numfmt: str | None = None,
):
    if value is not None:
        cell.value = value
    if font is not None:
        cell.font = font
    if fill is not None:
        cell.fill = fill
    if border is not None:
        cell.border = border
    if align is not None:
        cell.alignment = align
    if numfmt is not None:
        cell.number_format = numfmt
    return cell


def _style_block(
    ws,
    r1: int,
    c1: int,
    r2: int,
    c2: int,
    *,
    font: Font | None = None,
    fill: PatternFill | None = None,
    border: Border | None = None,
    align: Alignment | None = None,
    numfmt: str | None = None,
) -> None:
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            _apply(
                ws.cell(r, c),
                font=font,
                fill=fill,
                border=border,
                align=align,
                numfmt=numfmt,
            )


# ---------------------------------------------------------------------------
# Two-meter comparison workbook — based directly on the supplied template.
# ---------------------------------------------------------------------------
def _rewrite_pair_merges(ws, total1: int, rows2: int) -> None:
    title2 = total1 + 2
    total2 = total1 + 4 + rows2
    notes = total2 + 2
    sig_title = total2 + 4
    sig_body = total2 + 5
    for r in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(r))
    for rng in (
        "A1:F1", "B2:C2", "E2:F2", "B3:C3", "E3:F3", "B4:C4", "E4:F4",
        "A5:F5", f"A{total1}:B{total1}", f"A{title2}:F{title2}",
        f"A{total2}:B{total2}", f"A{notes}:F{notes}",
        f"A{sig_title}:C{sig_title}", f"D{sig_title}:F{sig_title}",
        f"A{sig_body}:C{sig_body}", f"D{sig_body}:F{sig_body}",
    ):
        ws.merge_cells(rng)


def _rebuild_pair_layout(ws, rows1: int, rows2: int) -> None:
    """Rebuild the dynamic part of the template after growing either data section."""
    total1 = 7 + rows1
    title2 = total1 + 2
    header2 = total1 + 3
    start2 = total1 + 4
    total2 = start2 + rows2
    notes = total2 + 2
    sig_title = total2 + 4
    sig_body = total2 + 5

    # Re-create semantic merges and exact row heights for the new coordinates.
    _rewrite_pair_merges(ws, total1, rows2)
    heights = {1: 36, 2: 25.5, 3: 25.5, 4: 25.5, 5: 24, 6: 31.5}
    for r in range(7, total1):
        heights[r] = 19.5
    heights[total1] = 24
    heights[total1 + 1] = 6
    heights[title2] = 24
    heights[header2] = 31.5
    for r in range(start2, total2):
        heights[r] = 19.5
    heights[total2] = 24
    heights[total2 + 1] = 6
    heights[notes] = 87.75
    heights[notes + 1] = 3.75
    heights[sig_title] = 21.75
    heights[sig_body] = 91.5
    for r in range(1, sig_body + 1):
        ws.row_dimensions[r].height = heights[r]

    # Strip stale validation ranges and add the expanded ranges.
    ws.data_validations.dataValidation.clear()
    last1 = total1 - 1
    last2 = total2 - 1
    dv_e = DataValidation(
        type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=False
    )
    dv_e.errorTitle = "耗电量输入有误"
    dv_e.error = "耗电量必须大于或等于 0"
    dv_e.showErrorMessage = True
    ws.add_data_validation(dv_e)
    dv_e.add(f"C7:C{last1}")
    dv_e.add(f"C{start2}:C{last2}")
    dv_h = DataValidation(
        type="decimal", operator="between", formula1="0", formula2="24", allow_blank=False
    )
    dv_h.errorTitle = "工作时间输入有误"
    dv_h.error = "工作时间应在 0–24 小时之间"
    dv_h.showErrorMessage = True
    ws.add_data_validation(dv_h)
    dv_h.add(f"D7:D{last1}")
    dv_h.add(f"D{start2}:D{last2}")
    ws.print_area = f"A1:F{sig_body}"


def _grow_pair_template(ws, delta1: int, delta2: int) -> None:
    """Resize both data bands of the supplied template (grow or shrink).

    No-data / non-running days are never written. When fewer than the
    template's ten rows remain, the unused blank rows are removed so they do
    not consume space in the printed confirmation sheet.
    """
    if not delta1 and not delta2:
        return
    for r in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(r))
    if delta1:
        if delta1 > 0:
            ws.insert_rows(17, delta1)
            for r in range(17, 17 + delta1):
                for c in range(1, 7):
                    ws.cell(r, c)._style = copy.copy(ws.cell(16, c)._style)
                ws.row_dimensions[r].height = 19.5
        else:
            # Remove empty template rows immediately above the first total.
            ws.delete_rows(17 + delta1, -delta1)
    if delta2:
        original_total2 = 31 + delta1
        if delta2 > 0:
            source_row = original_total2 - 1
            ws.insert_rows(original_total2, delta2)
            for r in range(original_total2, original_total2 + delta2):
                for c in range(1, 7):
                    ws.cell(r, c)._style = copy.copy(ws.cell(source_row, c)._style)
                ws.row_dimensions[r].height = 19.5
        else:
            ws.delete_rows(original_total2 + delta2, -delta2)


def _model_text(base: MeterResult, comp: MeterResult) -> str:
    a = str(base.meter.get("deviceName") or "").strip()
    b = str(comp.meter.get("deviceName") or "").strip()
    if a and b and a != b:
        return f"{a} / {b}"
    return a or b


def _fill_pair_sheet(wb, results: list[MeterResult], project_name: str, start: date, end: date) -> None:
    base, comp = results
    ws = wb["耗电确认表"]
    guide = wb["填写说明"]
    # Only valid operating days are recorded. Keep one blank placeholder row
    # if a meter has no valid day at all, so the template structure survives.
    rows1 = max(1, base.valid_days)
    rows2 = max(1, comp.valid_days)
    delta1, delta2 = rows1 - 10, rows2 - 10
    if delta1 or delta2:
        _grow_pair_template(ws, delta1, delta2)
        _rebuild_pair_layout(ws, rows1, rows2)

    total1 = 7 + rows1
    title2 = total1 + 2
    header2 = total1 + 3
    start2 = total1 + 4
    total2 = start2 + rows2
    notes = total2 + 2
    sig_body = total2 + 5
    last1 = total1 - 1
    last2 = total2 - 1
    base_name = base.name
    comp_name = comp.name

    # Header inputs. B4 (tester) and E2 (address) are not present in the API.
    ws["B2"] = project_name
    ws["E2"] = "待补充"
    ws["B3"] = f"{base_name} / {comp_name}"
    ws["E3"] = _model_text(base, comp) or "待补充"
    ws["B4"] = "待补充"

    # Make long project / device names wrap instead of clipping at merged-cell edges.
    for coord, text, width in (
        ("B2", project_name, 43.5),
        ("B3", f"{base_name} / {comp_name}", 43.5),
    ):
        cell = ws[coord]
        al = copy.copy(cell.alignment)
        al.wrap_text = True
        al.vertical = "center"
        cell.alignment = al
        lines = _lines_for(text, width - 2)
        if lines > 1:
            ws.row_dimensions[cell.row].height = max(ws.row_dimensions[cell.row].height or 25.5, 15 * lines + 8)

    # Generalize the hard-coded comparison name in the section title, notes and guide.
    title_cell = ws.cell(title2, 1)
    if isinstance(title_cell.value, str):
        title_cell.value = title_cell.value.replace("雷利电机", comp_name)
    notes_cell = ws.cell(notes, 1)
    if isinstance(notes_cell.value, str):
        note_value = notes_cell.value.replace("雷利电机", comp_name)
        warnings = []
        if base.low_confidence_days:
            warnings.append(f"{base_name} {base.low_confidence_days} 天")
        if comp.low_confidence_days:
            warnings.append(f"{comp_name} {comp.low_confidence_days} 天")
        if warnings:
            note_value = note_value.rstrip("\r\n \t") + (
                "\n6. 低可信度提示：以下有效日的功率采样覆盖率不足 90%，请结合现场情况核对——"
                + "、".join(warnings) + "；电表编号 " + base.meter_number + " / " + comp.meter_number + "。"
            )
        notes_cell.value = note_value
    for row in guide.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and "雷利电机" in cell.value:
                cell.value = cell.value.replace("雷利电机", comp_name)
    # Bounds below the note block can grow when either table is longer than the
    # template's 10 rows. Keep the savings-rate formula pointing at the actual
    # totals (insert_rows does not rewrite cross-row references).
    ws["E4"] = f'=IFERROR((F{total1}-F{total2})/F{total1},"—")'
    notes_text = ws.cell(notes, 1).value
    if isinstance(notes_text, str):
        lines = _lines_for(notes_text, 106)
        ws.row_dimensions[notes].height = max(90, 12.5 * lines + 12)

    # Section 1: baseline.
    for i in range(rows1):
        r = 7 + i
        if i < len(base.days):
            day = base.days[i]
            ws.cell(r, 1, day.day)
            ws.cell(r, 2, base_name)
            ws.cell(r, 3, day.kwh)
            ws.cell(r, 4, day.hours)
        else:
            ws.cell(r, 1, None)
            ws.cell(r, 2, None)
            ws.cell(r, 3, None)
            ws.cell(r, 4, None)
        ws.cell(r, 5, f'=IF(D{r}="","",ROUND(24-D{r},2))')
        ws.cell(r, 6, f'=IF(OR(C{r}="",D{r}=""),"",IFERROR(C{r}/D{r},""))')
    ws.cell(total1, 1, "合  计")
    ws.cell(total1, 2, None)
    ws.cell(total1, 3, f'=IF(COUNT(C7:C{last1})=0,"",SUM(C7:C{last1}))')
    ws.cell(total1, 4, f'=IF(COUNT(D7:D{last1})=0,"",SUM(D7:D{last1}))')
    ws.cell(total1, 5, f'=IF(COUNT(E7:E{last1})=0,"",SUM(E7:E{last1}))')
    ws.cell(total1, 6, f'=IFERROR(C{total1}/D{total1},"")')

    # Section 2: comparison.
    for i in range(rows2):
        r = start2 + i
        if i < len(comp.days):
            day = comp.days[i]
            ws.cell(r, 1, day.day)
            ws.cell(r, 2, comp_name)
            ws.cell(r, 3, day.kwh)
            ws.cell(r, 4, day.hours)
        else:
            ws.cell(r, 1, None)
            ws.cell(r, 2, None)
            ws.cell(r, 3, None)
            ws.cell(r, 4, None)
        ws.cell(r, 5, f'=IF(D{r}="","",ROUND(24-D{r},2))')
        ws.cell(r, 6, f'=IF(OR(C{r}="",D{r}=""),"",IFERROR(C{r}/D{r},""))')
    ws.cell(total2, 1, "合  计")
    ws.cell(total2, 2, None)
    ws.cell(total2, 3, f'=IF(COUNT(C{start2}:C{last2})=0,"",SUM(C{start2}:C{last2}))')
    ws.cell(total2, 4, f'=IF(COUNT(D{start2}:D{last2})=0,"",SUM(D{start2}:D{last2}))')
    ws.cell(total2, 5, f'=IF(COUNT(E{start2}:E{last2})=0,"",SUM(E{start2}:E{last2}))')
    ws.cell(total2, 6, f'=IFERROR(C{total2}/D{total2},"")')

    ws.freeze_panes = None
    ws.sheet_view.showGridLines = False
    try:
        wb.calculation.fullCalcOnLoad = True
    except Exception:
        pass


def _make_pair_workbook(results: list[MeterResult], project_name: str, start: date, end: date):
    # Fixed official template: verify its digest before loading a private copy.
    wb = load_workbook(verify_template())
    if wb.sheetnames != ["耗电确认表", "填写说明"]:
        raise ValueError("对比模板结构异常，应为“耗电确认表”和“填写说明”两个工作表")
    _fill_pair_sheet(wb, results, project_name, start, end)
    return wb


def verify_period_template() -> Path:
    path = resource_path("assets/耗电统计模板_同表前后对比.xlsx")
    try:
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
    except OSError as exc:
        raise RuntimeError("无法读取同表前后对比模板，请重新解压完整程序包。") from exc
    if digest != PERIOD_TEMPLATE_SHA256:
        raise RuntimeError("同表前后对比模板校验失败，已停止导出，请重新解压完整程序包。")
    return path


def _period_band(ws, title_row: int, result: MeterResult, interval: tuple[date, date]) -> int:
    """Write one stage; the second column shows coverage, not another device."""
    start, end = interval
    title = ws.cell(title_row, 1)
    title.value += (f"    {start} 至 {end}    有效 {result.valid_days} / {(end-start).days+1} 天"
                    f"\n运行阈值 {result.threshold:.3f} kW    低可信度 {result.low_confidence_days} 天")
    title.alignment = _align("left", wrap=True, indent=1)
    ws.row_dimensions[title_row].height = 43
    first = title_row + 2
    total = first + max(1, result.valid_days)
    for r, day in enumerate(result.days, first):
        ws.cell(r, 1, day.day).number_format = "yyyy-mm-dd"
        cell = ws.cell(r, 2, day.coverage)
        if day.coverage < 0.9:
            cell.fill = _fill("FFE8C3")
        ws.cell(r, 3, day.kwh)
        ws.cell(r, 4, day.hours)
        ws.cell(r, 5, f'=IF(D{r}="","",ROUND(24-D{r},2))')
        ws.cell(r, 6, f'=IF(OR(C{r}="",D{r}=""),"",IFERROR(C{r}/D{r},""))')
    if not result.days:
        ws.cell(first, 2, "无有效运行数据")
        ws.cell(first, 5).value = ws.cell(first, 6).value = None
    for col in 'CDE':
        addr = f'{col}{first}:{col}{total-1}'
        ws[f'{col}{total}'] = f'=IF(COUNT({addr})=0,"",SUM({addr}))'
    ws[f'F{total}'] = f'=IFERROR(C{total}/D{total},"")'
    return total


def _make_period_workbook(results: list[MeterResult], project_name: str, periods: PeriodSpec):
    before, after = results
    if not before.meter_number or before.meter_number != after.meter_number:
        raise ValueError("同表对比需使用同一电表编号的两段数据。")
    for result, (start, end) in zip(results, (periods.before, periods.after)):
        if any(not start <= day.day <= end for day in result.days):
            raise ValueError("对比数据超出所选时段，请重新预览。")
    wb = load_workbook(verify_period_template())
    ws = wb["耗电确认表"]
    n1, n2 = max(1, before.valid_days), max(1, after.valid_days)
    _grow_pair_template(ws, n1 - 10, n2 - 10)
    if (n1, n2) != (10, 10):
        _rebuild_pair_layout(ws, n1, n2)
    for coord, value in (("B2", project_name), ("B3", before.name), ("E2", before.meter_number)):
        cell = ws[coord]
        cell.value = value
        cell.data_type = 's'
        cell.alignment = _align("left", wrap=True, indent=1)
        row = ws.row_dimensions[cell.row]
        row.height = max(row.height or 26, _lines_for(value, 38 if coord[0] == 'B' else 22) * 16 + 8)
    for coord, stamp in (("B4", today()), ("E3", periods.switch)):
        ws[coord] = stamp
        ws[coord].number_format = "yyyy-mm-dd"
    t1 = _period_band(ws, 5, before, periods.before)
    t2 = _period_band(ws, t1 + 2, after, periods.after)
    ws["E4"] = f'=IFERROR(IF(OR(F{t1}="",F{t2}="",F{t1}=0),"—",(F{t1}-F{t2})/F{t1}),"—")'
    notes = ws.cell(t2 + 2, 1)
    switch = "计入更换前" if periods.switch == periods.before[1] else (
        "计入更换后" if periods.switch == periods.after[0] else "未计入统计")
    # Fill the template's numbered switch-day placeholder without touching the
    # following responsibility disclaimer, which must remain item 5.
    clause = (f"4. 切换日{switch}。阈值依据：更换前 — {before.threshold_basis}；"
              f"更换后 — {after.threshold_basis}。")
    note_lines = str(notes.value).splitlines()
    for index, line in enumerate(note_lines):
        if line.startswith("4. 切换日："):
            note_lines[index] = clause
            break
    else:
        disclaimer = next((i for i, line in enumerate(note_lines) if line.startswith("5. 本表“测试人员”")), None)
        if disclaimer is None:
            raise ValueError("同表前后对比模板缺少切换日条款或免责声明，已停止导出。")
        note_lines.insert(disclaimer, clause)
    notes.value = "\n".join(note_lines)
    alignment = copy.copy(notes.alignment)
    alignment.wrap_text = True
    notes.alignment = alignment
    ws.row_dimensions[notes.row].height = max(90, _lines_for(notes.value, 106) * 12.5 + 12)
    ws.page_setup.fitToHeight = 1 if n1 + n2 <= 24 else 0
    ws.page_setup.fitToWidth = 1
    ws.freeze_panes = None
    wb.calculation.fullCalcOnLoad = True
    wb.active = 0
    return wb


# ---------------------------------------------------------------------------
# Single-meter confirmation sheet
# ---------------------------------------------------------------------------
def _detail_sheet(wb: Workbook, result: MeterResult, project_name: str, start: date, end: date):
    ws = wb.create_sheet(title=result.meter_number or "电表")
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = NAVY
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 17
    ws.column_dimensions["D"].width = 18
    ws.column_dimensions["E"].width = 18
    ws.column_dimensions["F"].width = 22
    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 24
    ws.row_dimensions[3].height = 24
    ws.row_dimensions[4].height = 24
    ws.row_dimensions[5].height = 24
    ws.row_dimensions[6].height = 34

    title_font = _font(18, True, "FFFFFF")
    title_fill = _fill(NAVY)
    title_border = _border(NAVY)
    _apply(ws.cell(1, 1, "耗电数据确认表"), font=title_font, fill=title_fill, border=title_border, align=_align())
    _style_block(ws, 1, 1, 1, 6, font=title_font, fill=title_fill, border=title_border, align=_align())
    ws.merge_cells("A1:F1")

    label_font = _font(11, True, NAVY)
    label_fill = _fill(MID_BLUE)
    label_border = _border("8EA9DB")
    val_font = _font(11, False, NAVY)
    val_fill = _fill("FFFFFF")
    period = f"{start.isoformat()} 至 {end.isoformat()}"
    rows = [
        (2, "项目名称", project_name, "电表编号", str(result.meter_number), True, False),
        (3, "设备名称", result.name, "设备型号", str(result.meter.get("deviceName") or ""), True, False),
        (4, "统计周期", period, "有效天数", result.valid_days, True, True),
    ]
    for r, l1, v1, l2, v2, _, is_days in rows:
        _apply(ws.cell(r, 1, l1), font=label_font, fill=label_fill, border=label_border, align=_align())
        for c in (2, 3):
            _apply(ws.cell(r, c, v1 if c == 2 else None), font=val_font, fill=val_fill, border=label_border,
                   align=_align("left", "center", wrap=True, indent=1))
        _apply(ws.cell(r, 4, l2), font=label_font, fill=label_fill, border=label_border, align=_align())
        for c in (5, 6):
            _apply(ws.cell(r, c), font=val_font, fill=val_fill, border=label_border, align=_align())
        if r == 2:
            ws.cell(r, 5).value = v2
            ws.cell(r, 5).number_format = "@"
            lines = _lines_for(str(v1), 37)
            if lines > 1:
                ws.row_dimensions[r].height = max(24, 15 * lines + 7)
        elif r == 3:
            ws.cell(r, 6).value = v2
            ws.cell(r, 6).alignment = _align("left", "center", wrap=True, indent=1)
            lines = _lines_for(str(v1), 37)
            if lines > 1:
                ws.row_dimensions[r].height = max(24, 15 * lines + 7)
        else:
            ws.cell(r, 5).value = v2
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)

    bar_font = _font(12, True, "FFFFFF")
    bar_fill = _fill(BLUE)
    _apply(ws.cell(5, 1, "一、日常耗电记录"), font=bar_font, fill=bar_fill, align=_align("left", "center", indent=1))
    _style_block(ws, 5, 1, 5, 6, font=bar_font, fill=bar_fill, align=_align("left", "center", indent=1))
    ws.merge_cells("A5:F5")

    headers = [
        "日期", "设备名称", "当天耗电(kWh)", "当天工作时间(h)", "当天停机时间(h)", "当天每小时耗电(kWh/h)",
    ]
    head_font = _font(10, True, NAVY)
    head_fill = _fill(HEAD_BLUE)
    head_border = _border("8EA9DB")
    for c, text in enumerate(headers, 1):
        _apply(ws.cell(6, c, text), font=head_font, fill=head_fill, border=head_border,
               align=_align("center", "center", wrap=True))

    data_font = _font(10, False, NAVY)
    data_border = _border(LIGHT_BORDER)
    date_style = _align("center", "center")
    dev_lines = _lines_for(result.name, 20)
    dev_height = max(21, 14 * dev_lines + 5)
    if result.days:
        for i, day in enumerate(result.days):
            r = 7 + i
            ws.row_dimensions[r].height = dev_height
            _apply(ws.cell(r, 1, day.day), font=data_font, fill=_fill("FFFFFF"), border=data_border,
                   align=date_style, numfmt="yyyy-mm-dd")
            _apply(ws.cell(r, 2, "=$B$3"), font=data_font, fill=_fill("FFFFFF"), border=data_border,
                   align=_align("center", "center", wrap=True))
            _apply(ws.cell(r, 3, day.kwh), font=data_font, fill=_fill("FFFFFF"), border=data_border,
                   align=date_style, numfmt="0.###")
            _apply(ws.cell(r, 4, day.hours), font=data_font, fill=_fill("FFFFFF"), border=data_border,
                   align=date_style, numfmt="0.###")
            _apply(ws.cell(r, 5, f'=IF(D{r}="","",ROUND(24-D{r},2))'), font=data_font, fill=_fill(PALE_BLUE),
                   border=data_border, align=date_style, numfmt="0.###")
            _apply(ws.cell(r, 6, f'=IF(OR(C{r}="",D{r}=""),"",IFERROR(C{r}/D{r},""))'), font=data_font,
                   fill=_fill(PALE_BLUE), border=data_border, align=date_style, numfmt="0.###")
        total = 7 + len(result.days)
        last = total - 1
        ws.row_dimensions[total].height = 24
        ws.row_dimensions[total + 1].height = 8
        ws.row_dimensions[total + 2].height = 32
        total_font = _font(11, True, NAVY)
        total_fill = _fill(HEAD_BLUE)
        total_border = _border("5B7DB1")
        ws.cell(total, 1, "合  计")
        ws.cell(total, 2, None)
        ws.cell(total, 3, f"=SUM(C7:C{last})")
        ws.cell(total, 4, f"=SUM(D7:D{last})")
        ws.cell(total, 5, f"=SUM(E7:E{last})")
        ws.cell(total, 6, f'=IFERROR(C{total}/D{total},"")')
        for c in range(1, 7):
            _apply(ws.cell(total, c), font=total_font, fill=total_fill, border=total_border,
                   align=_align(), numfmt="0.###")
        note = total + 2
        ws.merge_cells(start_row=note, start_column=1, end_row=note, end_column=6)
        note_text = (
            "说明：1. 已剔除无数据或设备未运行（工作时间为0）的日期。"
            "2. 停机时间=24-工作时间；每小时耗电=耗电量÷工作时间；"
            "合计每小时耗电=合计耗电量÷合计工作时间。"
        )
        if result.low_confidence_days:
            note_text += (
                f"3. 低可信度提示：有 {result.low_confidence_days} 个有效日的功率采样覆盖率低于 90%，"
                "请结合实际运行情况核对。"
            )
        _apply(ws.cell(note, 1, note_text), font=_font(9, False, "595959"), fill=_fill("FFFFFF"),
               align=_align("left", "center", wrap=True))
        ws.row_dimensions[note].height = max(32, 13.5 * _lines_for(note_text, 108) + 8)
    else:
        ws.row_dimensions[7].height = 30
        ws.row_dimensions[8].height = 8
        ws.row_dimensions[9].height = 28
        _style_block(ws, 7, 1, 7, 6, font=_font(11, True, NAVY), fill=_fill(PALE_BLUE),
                     border=_border(LIGHT_BORDER), align=_align())
        ws.cell(7, 1, "统计期内无有效运行数据（无数据或设备未运行）")
        ws.merge_cells("A7:F7")
        note = 9
        ws.merge_cells("A9:F9")
        _apply(ws.cell(9, 1, "说明：已剔除无数据或设备未运行的日期，因此本表统计期内无有效日记录。"),
               font=_font(9, False, "595959"), fill=_fill("FFFFFF"), align=_align("left", "center", wrap=True))

    first_unused = (7 + len(result.days) + 2) if result.days else 9
    ws.freeze_panes = "A7"
    ws.print_area = f"A1:F{first_unused}"
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    # The original single-page confirmation style is kept for ordinary ranges.
    # Very long ranges may span several printable pages instead of shrinking
    # to illegible text on one sheet.
    ws.page_setup.fitToHeight = 1 if len(result.days) <= 32 else 0
    if len(result.days) > 32:
        ws.print_title_rows = "1:6"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.3
    ws.page_margins.right = 0.3
    ws.page_margins.top = 0.4
    ws.page_margins.bottom = 0.4
    ws.page_margins.header = 0.2
    ws.page_margins.footer = 0.2
    ws.print_options.horizontalCentered = True
    ws.oddFooter.center.text = "第 &P 页 / 共 &N 页"
    ws.print_options.horizontalCentered = True
    return ws


# ---------------------------------------------------------------------------
# Multi-meter comparison overview
# ---------------------------------------------------------------------------
def _overview_sheet(wb: Workbook, results: list[MeterResult], project_name: str, start: date, end: date):
    ws = wb.create_sheet(title="耗电对比", index=0)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = NAVY
    widths = {"A": 7, "B": 22, "C": 30, "D": 16, "E": 11, "F": 17, "G": 16, "H": 20, "I": 22, "J": 32}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    # Title
    ws.row_dimensions[1].height = 38
    title_font = _font(18, True, "FFFFFF")
    _style_block(ws, 1, 1, 1, 10, font=title_font, fill=_fill(NAVY), border=_border(NAVY), align=_align())
    ws.cell(1, 1, "耗电对比总览")
    ws.merge_cells("A1:J1")

    # Information block
    label_font = _font(11, True, NAVY)
    label_fill = _fill(MID_BLUE)
    label_border = _border("8EA9DB")
    val_font = _font(11, False, NAVY)
    val_fill = _fill("FFFFFF")
    info = [
        (2, "项目名称", project_name, "统计周期", f"{start.isoformat()} 至 {end.isoformat()}"),
        (3, "电表数量", f"{len(results)} 只", "生成时间", datetime.now().strftime("%Y-%m-%d %H:%M")),
        (4, "统计口径", "仅计工作时间>0的有效运行日；工时按超过阈值的5分钟功率采样点累计", "输出结构", "总览 + 每只电表1张明细表"),
    ]
    for r, *cells in info:
        ws.row_dimensions[r].height = 24
        # A:B label, C:F value, G:H label, I:J value
        for c in (1, 2):
            _apply(ws.cell(r, c), font=label_font, fill=label_fill, border=label_border, align=_align())
        for c in range(3, 7):
            _apply(ws.cell(r, c), font=val_font, fill=val_fill, border=label_border,
                   align=_align("left", "center", wrap=True, indent=1))
        for c in (7, 8):
            _apply(ws.cell(r, c), font=label_font, fill=label_fill, border=label_border, align=_align())
        for c in range(9, 11):
            _apply(ws.cell(r, c), font=val_font, fill=val_fill, border=label_border,
                   align=_align("left", "center", wrap=True, indent=1))
        for c, val in zip((1, 3, 7, 9), cells):
            ws.cell(r, c, val)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=10)
    ws.row_dimensions[2].height = max(24, 15 * _lines_for(project_name, 70) + 8)
    ws.row_dimensions[4].height = max(24, 15 * _lines_for(str(ws.cell(4, 3).value), 68) + 8)
    ws.row_dimensions[5].height = 8
    ws.row_dimensions[6].height = 26
    _style_block(ws, 6, 1, 6, 10, font=_font(12, True, "FFFFFF"), fill=_fill(BLUE),
                 align=_align("left", "center", indent=1))
    ws.cell(6, 1, "一、各电表耗电汇总")
    ws.merge_cells("A6:J6")

    ws.row_dimensions[7].height = 38
    headers = [
        "序号", "电表编号", "设备名称", "设备型号", "有效天数", "总耗电\n(kWh)",
        "总工作时间\n(h)", "平均每天耗电\n(kWh/天)", "工作小时平均耗电\n(kWh/h)", "备注",
    ]
    head_font = _font(10, True, NAVY)
    head_fill = _fill(HEAD_BLUE)
    head_border = _border("8EA9DB")
    for c, text in enumerate(headers, 1):
        _apply(ws.cell(7, c, text), font=head_font, fill=head_fill, border=head_border,
               align=_align("center", "center", wrap=True))

    data_font = _font(10, False, NAVY)
    data_border = _border(LIGHT_BORDER)
    start_row = 8
    for i, res in enumerate(results):
        r = start_row + i
        lines = max(_lines_for(res.name, widths["C"] - 2), 1)
        ws.row_dimensions[r].height = max(24, 14 * lines + 6)
        fill = _fill("FFFFFF" if i % 2 == 0 else PALE_BLUE)
        values = [
            i + 1,
            str(res.meter_number),
            res.name,
            str(res.meter.get("deviceName") or ""),
            res.valid_days,
            res.total_energy if res.valid_days else None,
            res.total_hours if res.valid_days else None,
            res.avg_daily if res.valid_days else None,
            res.avg_work if res.valid_days else None,
            "无有效运行数据" if res.valid_days == 0
            else (f"低可信度：{res.low_confidence_days}天覆盖率<90%" if res.low_confidence_days else ""),
        ]
        formats = [None, "@", None, None, "0", "#,##0.00", "#,##0.00", "#,##0.00", "#,##0.00", None]
        aligns = [
            _align(), _align(), _align("left", "center", wrap=True, indent=1), _align(),
            _align(), _align("right", "center"), _align("right", "center"),
            _align("right", "center"), _align("right", "center"), _align("center", "center", wrap=True),
        ]
        for c, val in enumerate(values, 1):
            _apply(ws.cell(r, c, val), font=data_font, fill=fill, border=data_border,
                   align=aligns[c - 1], numfmt=formats[c - 1])
        if res.valid_days == 0:
            ws.cell(r, 10).font = _font(10, True, "C00000")

    last_data = start_row + len(results) - 1
    note_row = last_data + 2
    # Two wrapped lines at 9pt plus breathing room (Excel/WPS render consistently).
    ws.row_dimensions[note_row].height = 46
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=10)
    note = (
        "说明：1. 有效日仅包含日耗电和工作时间均有值且工作时间>0的日期。"
        "2. 平均每天耗电=总耗电÷有效天数；工作小时平均耗电=总耗电÷总工作时间。"
        "3. 工作时间按电表有功功率超过该表运行阈值的5分钟采样点累计；"
        "阈值可在软件“高级阈值设置”中逐表调整。"
    )
    _apply(ws.cell(note_row, 1, note), font=_font(9, False, "595959"), fill=_fill("FFFFFF"),
           align=_align("left", "center", wrap=True))
    ws.freeze_panes = "A8"
    ws.auto_filter.ref = f"A7:J{last_data}"
    ws.print_area = f"A1:J{note_row}"
    ws.print_title_rows = "1:7"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.3
    ws.page_margins.right = 0.3
    ws.page_margins.top = 0.4
    ws.page_margins.bottom = 0.4
    ws.page_margins.header = 0.2
    ws.page_margins.footer = 0.2
    ws.print_options.horizontalCentered = True
    ws.oddFooter.center.text = "第 &P 页 / 共 &N 页"
    return ws


def _unique_sheet_title(base: str, existing: set[str]) -> str:
    cleaned = re.sub(r"[\[\]:*?/\\]", "_", str(base or "电表")).strip("'") or "电表"
    cleaned = cleaned[:31]
    title = cleaned
    n = 2
    while title in existing:
        suffix = f"_{n}"
        title = cleaned[: 31 - len(suffix)] + suffix
        n += 1
    existing.add(title)
    return title


def build_workbook(
    results: list[MeterResult],
    project_name: str,
    start: date,
    end: date,
    target: Path,
):
    """Build in memory and return a Workbook for the requested selection size."""
    if len(results) == 1:
        wb = Workbook()
        wb.remove(wb.active)
        _detail_sheet(wb, results[0], project_name, start, end)
    elif len(results) == 2:
        wb = _make_pair_workbook(results, project_name, start, end)
    else:
        wb = Workbook()
        wb.remove(wb.active)
        _overview_sheet(wb, results, project_name, start, end)
        used: set[str] = {"耗电对比"}
        for res in results:
            ws = _detail_sheet(wb, res, project_name, start, end)
            title = _unique_sheet_title(res.meter_number or res.name, used)
            ws.title = title
    try:
        wb.calculation.fullCalcOnLoad = True
    except Exception:
        pass
    wb.active = 0
    return wb


def write_workbook(
    results: list[MeterResult],
    project_name: str,
    start: date,
    end: date,
    target: Path,
    overwrite: bool = False,
) -> Path:
    return _write_atomic(target, overwrite, lambda: build_workbook(results, project_name, start, end, target))


def write_period_workbook(
    results: list[MeterResult], project_name: str, periods: PeriodSpec, target: Path, overwrite: bool = False,
) -> Path:
    return _write_atomic(target, overwrite, lambda: _make_period_workbook(results, project_name, periods))


def _write_atomic(target: Path, overwrite: bool, build: Callable[[], Workbook]) -> Path:
    target.parent.mkdir(parents=True, exist_ok=True)
    if target.exists() and not overwrite:
        raise FileExistsError(str(target))
    temp = target.with_name(f".{target.stem}.{uuid.uuid4().hex[:8]}.tmp.xlsx")
    try:
        wb = build()
        try:
            wb.save(temp)
        finally:
            wb.close()
        # On Windows rename refuses a file created after the initial check.
        if overwrite:
            os.replace(temp, target)
        elif os.name == 'nt':
            os.rename(temp, target)
        else:
            os.link(temp, target)
    except PermissionError as exc:
        raise PermissionError(
            f"无法写入“{target.name}”，文件可能正被 Excel/WPS 打开。请关闭该文件后重试。"
        ) from exc
    finally:
        if temp.exists():
            try:
                temp.unlink()
            except OSError:
                pass
    return target
