"""Calculation snapshot shared by preview and export without an Excel dependency."""
from dataclasses import dataclass
from datetime import date
from pathlib import Path

from . import config
from .service import MeterResult


@dataclass(frozen=True)
class PeriodSpec:
    switch: date
    before: tuple[date, date]
    after: tuple[date, date]
    thresholds: tuple[float, float]


@dataclass(frozen=True)
class ReportSnapshot:
    project_id: str
    project_name: str
    start: date
    end: date
    results: list[MeterResult]
    periods: PeriodSpec | None = None

    @property
    def saving_rate(self) -> float | None:
        if len(self.results) != 2 or not all(r.valid_days for r in self.results):
            return None
        base, comparison = (r.avg_work for r in self.results)
        if not base or comparison is None:
            return None
        return (base - comparison) / base

    def planned_path(self) -> Path:
        if self.periods is None:
            return config.build_output_path(self.project_name)
        project = config.safe_project_filename(self.project_name)
        number = config.safe_project_filename(self.results[0].meter_number)
        return config.OUTPUT_DIR / f'{project}-同表前后对比-{number}-{config.today().isoformat()}.xlsx'

    def export(self, target: Path, overwrite: bool) -> None:
        from . import reporting
        if self.periods is not None:
            reporting.write_period_workbook(self.results, self.project_name, self.periods, target, overwrite=overwrite)
        else:
            reporting.write_workbook(self.results, self.project_name, self.start, self.end, target, overwrite=overwrite)
