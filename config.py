"""Project settings, read from config.yaml."""
from __future__ import annotations

from dataclasses import dataclass, fields
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parents[1]
ALL_SKILLS = "All skills"


def _hhmm_to_seconds(text: str) -> int:
    hours, minutes = (int(part) for part in text.split(":"))
    return hours * 3600 + minutes * 60


@dataclass(frozen=True)
class Settings:
    raw_file: str = "data/raw/01 Call-Center-Dataset.xlsx"
    open_time: str = "09:00"
    close_time: str = "18:00"
    interval_minutes: int = 30
    sl_target: float = 0.80
    sl_seconds: int = 20
    abandon_target: float = 0.05
    acw_seconds: float = 0.0
    shrinkage: float = 0.30
    max_occupancy: float = 0.85
    forecast_weeks: int = 4
    variance_tolerance: float = 0.15

    def __post_init__(self) -> None:
        if not 0 < self.sl_target < 1:
            raise ValueError("sl_target must be between 0 and 1 (e.g. 0.80)")
        if not 0 <= self.shrinkage < 1:
            raise ValueError("shrinkage must be between 0 and 1 (e.g. 0.30)")
        if not 0 < self.max_occupancy <= 1:
            raise ValueError("max_occupancy must be above 0 and at most 1")
        if (self.close_seconds - self.open_seconds) % self.interval_seconds:
            raise ValueError("opening hours must divide into whole intervals")

    @property
    def interval_seconds(self) -> int:
        return self.interval_minutes * 60

    @property
    def interval_hours(self) -> float:
        return self.interval_minutes / 60

    @property
    def open_seconds(self) -> int:
        return _hhmm_to_seconds(self.open_time)

    @property
    def close_seconds(self) -> int:
        return _hhmm_to_seconds(self.close_time)

    @property
    def n_intervals(self) -> int:
        return (self.close_seconds - self.open_seconds) // self.interval_seconds

    @property
    def raw_path(self) -> Path:
        path = Path(self.raw_file)
        return path if path.is_absolute() else ROOT / path

    def interval_label(self, index: int) -> str:
        start = self.open_seconds + index * self.interval_seconds
        return f"{start // 3600:02d}:{(start % 3600) // 60:02d}"


def load_settings(path: str | Path | None = None) -> Settings:
    path = Path(path) if path else ROOT / "config.yaml"
    if not path.exists():
        return Settings()
    data = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    known = {f.name for f in fields(Settings)}
    unknown = sorted(set(data) - known)
    if unknown:
        raise ValueError(f"Unknown setting(s) in {path.name}: {unknown}")
    return Settings(**data)
