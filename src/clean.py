"""Политика очистки дневного ряда Open-Meteo (Алматы).

Порядок шагов (менять только вместе с текстом отчёта, гл. 3):
1. Переименование столбцов (убираем единицы и суффикс модели).
2. Типы: дата → datetime, числа → float, код погоды → Int64.
3. Дубликаты по ключу `date` (keep="first") + проверка пропущенных дат календаря.
4. Физические проверки диапазонов: невозможные значения → NaN (не удаляем строку).
5. Пропуски: t_mean восстанавливаем как (t_max + t_min) / 2 с флагом;
   если нет ни t_mean, ни пары max/min — строку удаляем (целевая неизвестна).
   Остальные признаки не заполняем — оставляем NaN и флаг.
6. Согласованность: t_min <= t_mean <= t_max; нарушения помечаем флагом.
7. Выбросы: IQR-правило по t_mean ВНУТРИ календарного месяца (иначе зима
   целиком стала бы «выбросом»). Только флаг — экстремумы и есть предмет
   исследования, удалять их нельзя.
8. Несогласованные метки: числовой WMO-код → понятная группа погоды;
   незнакомые коды → "other".
9. Полнота года: флаг year_complete, неполные годы не участвуют в годовых средних.
"""

from __future__ import annotations

import json
from pathlib import Path

import numpy as np
import pandas as pd

RENAME = {
    "time": "date",
    "weather_code": "wcode",
    "temperature_2m_max": "t_max",
    "temperature_2m_min": "t_min",
    "temperature_2m_mean": "t_mean",
    "apparent_temperature_mean": "t_apparent",
    "precipitation_sum": "precip_mm",
    "rain_sum": "rain_mm",
    "snowfall_sum": "snow_cm",
    "precipitation_hours": "precip_hours",
    "wind_speed_10m_max": "wind_max_kmh",
    "wind_direction_10m_dominant": "wind_dir_deg",
    "shortwave_radiation_sum": "radiation_mj",
    "et0_fao_evapotranspiration": "et0_mm",
}

TEMP_COLS = ["t_max", "t_min", "t_mean", "t_apparent"]
NUM_COLS = [
    "t_max", "t_min", "t_mean", "t_apparent", "precip_mm", "rain_mm", "snow_cm",
    "precip_hours", "wind_max_kmh", "wind_dir_deg", "radiation_mj", "et0_mm",
]

# Физически допустимые диапазоны для Алматы (с запасом).
VALID_RANGE = {
    "t_max": (-50, 50), "t_min": (-50, 50), "t_mean": (-50, 50), "t_apparent": (-60, 55),
    "precip_mm": (0, 300), "rain_mm": (0, 300), "snow_cm": (0, 200),
    "precip_hours": (0, 24), "wind_max_kmh": (0, 200), "wind_dir_deg": (0, 360),
    "radiation_mj": (0, 40), "et0_mm": (0, 20),
}

# WMO weather interpretation codes → группы (как в документации Open-Meteo).
WMO_GROUPS = {
    0: "clear", 1: "cloudy", 2: "cloudy", 3: "cloudy",
    45: "fog", 48: "fog",
    51: "drizzle", 53: "drizzle", 55: "drizzle", 56: "drizzle", 57: "drizzle",
    61: "rain", 63: "rain", 65: "rain", 66: "rain", 67: "rain",
    80: "rain", 81: "rain", 82: "rain",
    71: "snow", 73: "snow", 75: "snow", 77: "snow", 85: "snow", 86: "snow",
    95: "thunder", 96: "thunder", 99: "thunder",
}


def load_raw(path: Path) -> tuple[pd.DataFrame, dict]:
    """JSON ответа API → DataFrame (как есть) + метаданные точки."""
    payload = json.loads(Path(path).read_text(encoding="utf-8"))
    df = pd.DataFrame(payload["daily"])
    meta = {k: payload.get(k) for k in ("latitude", "longitude", "elevation", "timezone", "utc_offset_seconds")}
    meta["daily_units"] = payload.get("daily_units", {})
    return df, meta


def rename_columns(df: pd.DataFrame) -> pd.DataFrame:
    # Если запрошено несколько моделей, API добавляет суффикс _era5 — убираем.
    out = df.rename(columns=lambda c: c.removesuffix("_era5"))
    return out.rename(columns=RENAME)


def fix_types(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out["date"] = pd.to_datetime(out["date"], format="%Y-%m-%d", errors="coerce")
    for c in NUM_COLS:
        if c in out:
            out[c] = pd.to_numeric(out[c], errors="coerce").astype("float64")
    out["wcode"] = pd.to_numeric(out["wcode"], errors="coerce").astype("Int64")
    return out


def clean_daily(raw: pd.DataFrame) -> tuple[pd.DataFrame, dict, pd.DataFrame]:
    """Возвращает (чистая таблица, журнал шагов, примеры «грязных» строк)."""
    log: dict[str, float] = {"rows_raw": len(raw)}
    examples: list[pd.DataFrame] = []

    def keep_example(mask, rule, action, cols=("date", "t_min", "t_mean", "t_max")):
        if mask.any():
            ex = df.loc[mask, [c for c in cols if c in df]].head(3).copy()
            ex["rule"], ex["action"] = rule, action
            examples.append(ex)

    # 1–2
    df = fix_types(rename_columns(raw))
    log["bad_dates"] = int(df["date"].isna().sum())
    df = df.dropna(subset=["date"])

    # 3. дубликаты по дате
    dup = df.duplicated(subset=["date"], keep="first")
    keep_example(dup, "duplicate date", "dropped, keep first")
    log["duplicate_dates"] = int(dup.sum())
    df = df.loc[~dup].sort_values("date").reset_index(drop=True)
    full_range = pd.date_range(df["date"].min(), df["date"].max(), freq="D")
    log["missing_calendar_days"] = int(len(full_range) - len(df))

    # 4. физические диапазоны → NaN
    n_out_of_range = 0
    for c, (lo, hi) in VALID_RANGE.items():
        if c not in df:
            continue
        bad = df[c].notna() & ~df[c].between(lo, hi)
        keep_example(bad, f"{c} outside [{lo}, {hi}]", "set to NaN", ("date", c))
        n_out_of_range += int(bad.sum())
        df.loc[bad, c] = np.nan
    log["values_out_of_range"] = n_out_of_range

    # 5. пропуски
    log["missing_t_mean_before"] = int(df["t_mean"].isna().sum())
    can_fill = df["t_mean"].isna() & df["t_max"].notna() & df["t_min"].notna()
    keep_example(can_fill, "t_mean missing, max/min present", "t_mean = (max+min)/2, flag")
    df["t_mean_filled"] = can_fill.astype(int)
    df.loc[can_fill, "t_mean"] = (df.loc[can_fill, "t_max"] + df.loc[can_fill, "t_min"]) / 2
    no_target = df["t_mean"].isna()
    keep_example(no_target, "no temperature at all", "row dropped (target unknown)")
    log["rows_dropped_no_temp"] = int(no_target.sum())
    df = df.loc[~no_target].reset_index(drop=True)
    df["any_missing"] = df[NUM_COLS].isna().any(axis=1).astype(int)
    log["rows_with_other_missing"] = int(df["any_missing"].sum())

    # 6. согласованность min <= mean <= max (допуск 0.05 °C на округление)
    incons = (df["t_min"] > df["t_mean"] + 0.05) | (df["t_mean"] > df["t_max"] + 0.05)
    keep_example(incons, "t_min <= t_mean <= t_max violated", "flagged")
    df["temp_inconsistent"] = incons.astype(int)
    log["temp_inconsistent"] = int(incons.sum())

    # 7. выбросы: IQR внутри месяца (только флаг)
    month = df["date"].dt.month
    q1 = df.groupby(month)["t_mean"].transform(lambda s: s.quantile(0.25))
    q3 = df.groupby(month)["t_mean"].transform(lambda s: s.quantile(0.75))
    iqr = q3 - q1
    out_iqr = (df["t_mean"] < q1 - 1.5 * iqr) | (df["t_mean"] > q3 + 1.5 * iqr)
    keep_example(out_iqr, "t_mean outside monthly IQR fence", "flagged, NOT dropped (real extreme)")
    df["t_outlier_iqr"] = out_iqr.astype(int)
    log["t_outliers_iqr_flagged"] = int(out_iqr.sum())

    # 8. коды погоды → группы
    df["weather_group"] = df["wcode"].map(WMO_GROUPS).fillna("other").astype("category")
    log["unknown_weather_codes"] = int((df["weather_group"] == "other").sum())

    # 9. полнота года
    year = df["date"].dt.year
    n_days = df.groupby(year)["date"].transform("size")
    is_leap = (year % 4 == 0) & ((year % 100 != 0) | (year % 400 == 0))
    days_in_year = np.where(is_leap, 366, 365)
    df["year_complete"] = (n_days >= days_in_year).astype(int)
    log["incomplete_years"] = int(df.loc[df["year_complete"] == 0, "date"].dt.year.nunique())

    log["rows_clean"] = len(df)
    dirty = pd.concat(examples, ignore_index=True) if examples else pd.DataFrame(
        [{"rule": "no violations found", "action": "nothing to fix"}]
    )
    return df, log, dirty


def quality_table(raw: pd.DataFrame, clean: pd.DataFrame, log: dict) -> pd.DataFrame:
    """Таблица «до / после» для отчёта (гл. 3) и карточки Data quality."""
    raw_r = fix_types(rename_columns(raw))
    rows = [
        ("rows", log["rows_raw"], log["rows_clean"], "одна строка = один день в Алматы"),
        ("unique_dates", raw_r["date"].nunique(), clean["date"].nunique(), "ключ = date"),
        ("period_start", str(raw_r["date"].min().date()), str(clean["date"].min().date()), ""),
        ("period_end", str(raw_r["date"].max().date()), str(clean["date"].max().date()), ""),
        ("share_missing_t_mean", round(raw_r["t_mean"].isna().mean(), 5), round(clean["t_mean"].isna().mean(), 5),
         "целевая; заполнение только (max+min)/2"),
        ("share_missing_any_numeric", round(raw_r[NUM_COLS].isna().any(axis=1).mean(), 5),
         round(clean[NUM_COLS].isna().any(axis=1).mean(), 5), "прочие пропуски оставлены NaN"),
    ]
    tbl = pd.DataFrame(rows, columns=["metric", "before", "after", "note"])
    steps = pd.DataFrame(
        [(k, "", v, "журнал очистки") for k, v in log.items() if k not in ("rows_raw", "rows_clean")],
        columns=["metric", "before", "after", "note"],
    )
    return pd.concat([tbl, steps], ignore_index=True)
