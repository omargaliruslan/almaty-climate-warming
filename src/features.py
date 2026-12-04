"""Трансформации и признаки (гл. 4 отчёта).

Все операции векторизованы (pandas/NumPy), без циклов по строкам.
"""

from __future__ import annotations

import numpy as np
import pandas as pd

# --- Пороги (обоснование — в README и гл. 4 отчёта) ---
SUMMER_TMAX = 25.0   # ETCCDI SU: «летний день», t_max > 25 °C (международный индекс)
HOT_TMAX = 30.0      # «жаркий день», t_max >= 30 °C — порог проекта для теплового стресса
VERY_HOT_TMAX = 35.0 # «очень жаркий день», t_max >= 35 °C — экстремальная жара
FROST_TMIN = 0.0     # ETCCDI FD: день с заморозком, t_min < 0 °C
HEATING_TMEAN = 8.0  # отопительный период: среднесуточная <= 8 °C (СП РК 2.04-01-2017, СП 131.13330)
# Градусо-сутки по методике Eurostat: HDD = 18 - Tm, если Tm <= 15 °C; CDD = Tm - 21, если Tm >= 24 °C
HDD_REF, HDD_THRESHOLD = 18.0, 15.0
CDD_REF, CDD_THRESHOLD = 21.0, 24.0

# 1961–1990 — WMO Reference Period для долгосрочной оценки изменения климата.
# Это НЕ действующая стандартная норма (она сейчас 1991–2020), а фиксированная база сравнения.
BASE_START, BASE_END = 1961, 1990
RECENT_START, RECENT_END = 1996, 2025  # последние 30 полных лет

SEASON_OF_MONTH = {12: "зима", 1: "зима", 2: "зима", 3: "весна", 4: "весна", 5: "весна",
                   6: "лето", 7: "лето", 8: "лето", 9: "осень", 10: "осень", 11: "осень"}
SEASON_ORDER = ["зима", "весна", "лето", "осень"]


def add_calendar(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    d = out["date"]
    out["year"] = d.dt.year
    out["month"] = d.dt.month
    # день года в 365-дневном календаре: 29 февраля «склеиваем» с 28-м
    leap_after_feb = d.dt.is_leap_year & (d.dt.month > 2)
    out["doy"] = d.dt.dayofyear - leap_after_feb.astype(int)
    out.loc[d.dt.is_leap_year & (d.dt.month == 2) & (d.dt.day == 29), "doy"] = 59
    out["doy_sin"] = np.sin(2 * np.pi * out["doy"] / 365)
    out["doy_cos"] = np.cos(2 * np.pi * out["doy"] / 365)
    out["season"] = pd.Categorical(out["month"].map(SEASON_OF_MONTH), categories=SEASON_ORDER, ordered=True)
    # декабрь относим к зиме СЛЕДУЮЩЕГО года (зима 2020 = дек-2019 + янв/фев-2020)
    out["season_year"] = out["year"] + (out["month"] == 12).astype(int)
    out["decade"] = (out["year"] // 10) * 10
    out["decade_label"] = out["decade"].astype(str) + "s"
    out["era"] = pd.cut(out["year"], bins=[1939, 1960, 1990, 2100],
                        labels=["1940–1960", "1961–1990", "1991–2025"])
    return out


def add_weather_features(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out["dtr"] = out["t_max"] - out["t_min"]  # суточная амплитуда
    out["hdd"] = np.where(out["t_mean"] <= HDD_THRESHOLD, HDD_REF - out["t_mean"], 0.0)
    out["cdd"] = np.where(out["t_mean"] >= CDD_THRESHOLD, out["t_mean"] - CDD_REF, 0.0)
    out["summer_day"] = (out["t_max"] > SUMMER_TMAX).astype(int)
    out["hot_day"] = (out["t_max"] >= HOT_TMAX).astype(int)
    out["very_hot_day"] = (out["t_max"] >= VERY_HOT_TMAX).astype(int)
    out["frost_day"] = (out["t_min"] < FROST_TMIN).astype(int)
    out["heating_day"] = (out["t_mean"] <= HEATING_TMEAN).astype(int)
    out["day_type"] = pd.Categorical(
        np.select([out["frost_day"] == 1, out["hot_day"] == 1], ["заморозок", "жаркий"], default="умеренный"),
        categories=["заморозок", "умеренный", "жаркий"],
    )
    out["wet_day"] = (out["precip_mm"] >= 1.0).astype(int)
    out["temp_band"] = pd.cut(out["t_mean"], bins=[-60, -10, 0, 10, 20, 60],
                              labels=["< -10", "-10…0", "0…10", "10…20", "> 20"])
    return out


def doy_normals(df: pd.DataFrame, start: int = BASE_START, end: int = BASE_END, window: int = 31) -> pd.DataFrame:
    """Норма t_mean для каждого дня года по базовому периоду + круговое сглаживание.

    Норма считается ТОЛЬКО по 1961–1990, поэтому в признаки последующих лет
    не попадает информация из будущего.
    """
    base = df.loc[df["year"].between(start, end)]
    raw = base.groupby("doy")["t_mean"].agg(["mean", "std"]).reindex(range(1, 366))
    # круговое сглаживание (31 декабря соседствует с 1 января)
    pad = window // 2
    ext = pd.concat([raw.iloc[-pad:], raw, raw.iloc[:pad]])
    smooth = ext.rolling(window, center=True, min_periods=1).mean().iloc[pad:-pad]
    smooth.index = raw.index
    return smooth.rename(columns={"mean": "t_norm", "std": "t_norm_std"}).reset_index()


def merge_normals(df: pd.DataFrame, normals: pd.DataFrame, base_start=BASE_START, base_end=BASE_END):
    """LEFT JOIN по doy (many-to-one) + аномалия и метка «тёплый день».

    Порог «тёплого дня» = 2/3-квантиль аномалий базового периода, т.е. в 1961–1990
    таких дней по построению ~1/3. Если климат не меняется — доля так и останется 1/3.
    """
    n_before = len(df)
    out = df.merge(normals, on="doy", how="left", validate="many_to_one")
    assert len(out) == n_before, "join размножил строки!"
    out["t_anom"] = out["t_mean"] - out["t_norm"]
    base_mask = out["year"].between(base_start, base_end)
    threshold = float(out.loc[base_mask, "t_anom"].quantile(2 / 3))
    out["warm_day"] = (out["t_anom"] > threshold).astype(int)
    return out, threshold


def annual_table(df: pd.DataFrame) -> pd.DataFrame:
    """Годовые агрегаты — только полные годы."""
    d = df.loc[df["year_complete"] == 1]
    return (
        d.groupby("year")
        .agg(
            n_days=("date", "size"),
            t_mean=("t_mean", "mean"),
            t_max=("t_max", "mean"),
            t_min=("t_min", "mean"),
            t_anom=("t_anom", "mean"),
            dtr=("dtr", "mean"),
            precip_mm=("precip_mm", "sum"),
            snow_cm=("snow_cm", "sum"),
            summer_days=("summer_day", "sum"),
            hot_days=("hot_day", "sum"),
            very_hot_days=("very_hot_day", "sum"),
            frost_days=("frost_day", "sum"),
            heating_days=("heating_day", "sum"),
            warm_days=("warm_day", "sum"),
            hdd=("hdd", "sum"),
            cdd=("cdd", "sum"),
            radiation_mj=("radiation_mj", "mean"),
        )
        .reset_index()
        .assign(decade=lambda x: (x["year"] // 10) * 10)
    )


def seasonal_table(df: pd.DataFrame, min_days: int = 85) -> pd.DataFrame:
    """Средняя температура сезона по season_year; неполные сезоны отбрасываем."""
    g = (
        df.groupby(["season_year", "season"], observed=True)
        .agg(n_days=("date", "size"), t_mean=("t_mean", "mean"), t_max=("t_max", "mean"),
             t_min=("t_min", "mean"), precip_mm=("precip_mm", "sum"), snow_cm=("snow_cm", "sum"),
             snow_days=("snow_cm", lambda x: int((x >= 1.0).sum())), wet_days=("wet_day", "sum"))
        .reset_index()
    )
    g = g.loc[g["n_days"] >= min_days].rename(columns={"season_year": "year"})
    last_full = df.loc[df["year_complete"] == 1, "year"].max()
    return g.loc[g["year"] <= last_full].reset_index(drop=True)


def monthly_table(df: pd.DataFrame) -> pd.DataFrame:
    d = df.loc[df["year_complete"] == 1]
    return (
        d.groupby(["year", "month"])
        .agg(t_mean=("t_mean", "mean"), precip_mm=("precip_mm", "sum"), snow_cm=("snow_cm", "sum"),
             radiation_mj=("radiation_mj", "mean"), wind_max_kmh=("wind_max_kmh", "mean"),
             precip_hours=("precip_hours", "sum"), n_days=("date", "size"))
        .reset_index()
    )
