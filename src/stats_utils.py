"""Статистика для гл. 6–7: доверительные интервалы, тесты, OLS-диагностика.

Тесты берём из scipy; OLS пишем на NumPy, чтобы были видны формулы
(SE, t, p, ДИ, R², Durbin–Watson, VIF) — это спрашивают на защите.
"""

from __future__ import annotations

import numpy as np
import pandas as pd
from scipy import stats

SEED = 42


# ---------------- доверительные интервалы ----------------
def mean_t_ci(x, level=0.95):
    x = np.asarray(x, float)
    x = x[~np.isnan(x)]
    m, se = x.mean(), x.std(ddof=1) / np.sqrt(len(x))
    h = stats.t.ppf((1 + level) / 2, len(x) - 1) * se
    return m, m - h, m + h, se


def bootstrap_ci(x, func=np.mean, n_boot=5000, level=0.95, seed=SEED):
    rng = np.random.default_rng(seed)
    x = np.asarray(x, float)
    idx = rng.integers(0, len(x), size=(n_boot, len(x)))
    boot = func(x[idx], axis=1)
    a = (1 - level) / 2
    return func(x), np.quantile(boot, a), np.quantile(boot, 1 - a), boot


def bootstrap_diff_means(a, b, n_boot=5000, level=0.95, seed=SEED):
    rng = np.random.default_rng(seed)
    a, b = np.asarray(a, float), np.asarray(b, float)
    ba = a[rng.integers(0, len(a), (n_boot, len(a)))].mean(axis=1)
    bb = b[rng.integers(0, len(b), (n_boot, len(b)))].mean(axis=1)
    diff = bb - ba
    q = (1 - level) / 2
    return b.mean() - a.mean(), np.quantile(diff, q), np.quantile(diff, 1 - q)


# ---------------- тесты и размеры эффекта ----------------
def cohens_d(a, b):
    a, b = np.asarray(a, float), np.asarray(b, float)
    sp = np.sqrt(((len(a) - 1) * a.var(ddof=1) + (len(b) - 1) * b.var(ddof=1)) / (len(a) + len(b) - 2))
    return (b.mean() - a.mean()) / sp


def mannwhitney(a, b):
    u, p = stats.mannwhitneyu(b, a, alternative="two-sided")
    rank_biserial = 2 * u / (len(a) * len(b)) - 1  # >0: значения b чаще больше a
    return u, p, rank_biserial


def chi2_cramer(table: pd.DataFrame):
    chi2, p, dof, expected = stats.chi2_contingency(table.to_numpy())
    n = table.to_numpy().sum()
    v = np.sqrt(chi2 / (n * (min(table.shape) - 1)))
    return chi2, p, dof, v, expected


def mann_kendall(x):
    """Непараметрический тест монотонного тренда (стандарт в климатологии)."""
    x = np.asarray(x, float)
    n = len(x)
    diff = np.sign(x[None, :] - x[:, None])
    s = np.triu(diff, k=1).sum()
    _, counts = np.unique(x, return_counts=True)
    var_s = (n * (n - 1) * (2 * n + 5) - np.sum(counts * (counts - 1) * (2 * counts + 5))) / 18
    z = (s - np.sign(s)) / np.sqrt(var_s) if s != 0 else 0.0
    p = 2 * (1 - stats.norm.cdf(abs(z)))
    tau = s / (n * (n - 1) / 2)
    return s, z, p, tau


def sens_slope(t, x):
    t, x = np.asarray(t, float), np.asarray(x, float)
    i, j = np.triu_indices(len(t), k=1)
    return float(np.median((x[j] - x[i]) / (t[j] - t[i])))


# ---------------- регрессия ----------------
def ols(y, X, names):
    """МНК с классическими SE. X уже содержит столбец констант."""
    y, X = np.asarray(y, float), np.asarray(X, float)
    n, k = X.shape
    xtx_inv = np.linalg.pinv(X.T @ X)
    beta = xtx_inv @ X.T @ y
    fitted = X @ beta
    resid = y - fitted
    sigma2 = resid @ resid / (n - k)
    se = np.sqrt(np.diag(xtx_inv) * sigma2)
    tval = beta / se
    p = 2 * (1 - stats.t.cdf(np.abs(tval), n - k))
    tcrit = stats.t.ppf(0.975, n - k)
    ss_tot = ((y - y.mean()) ** 2).sum()
    r2 = 1 - (resid @ resid) / ss_tot
    coefs = pd.DataFrame({"term": names, "coef": beta, "se": se, "t": tval, "p_value": p,
                          "ci_low": beta - tcrit * se, "ci_high": beta + tcrit * se})
    return {"coefs": coefs, "r2": r2, "adj_r2": 1 - (1 - r2) * (n - 1) / (n - k),
            "resid": resid, "fitted": fitted, "n": n, "k": k, "sigma": np.sqrt(sigma2)}


def linear_trend(years, y):
    """Тренд y ~ a + b·year; наклон возвращаем в °C за 10 лет."""
    years, y = np.asarray(years, float), np.asarray(y, float)
    X = np.column_stack([np.ones_like(years), years - years.mean()])
    res = ols(y, X, ["const", "year"])
    row = res["coefs"].set_index("term").loc["year"]
    return {"slope_decade": row["coef"] * 10, "ci_low": row["ci_low"] * 10, "ci_high": row["ci_high"] * 10,
            "p_value": row["p_value"], "r2": res["r2"], "n": res["n"], "resid": res["resid"]}


def durbin_watson(resid):
    """≈2 — нет автокорреляции остатков; <1.5 — положительная автокорреляция."""
    r = np.asarray(resid, float)
    return float(np.sum(np.diff(r) ** 2) / np.sum(r ** 2))


def vif(df: pd.DataFrame) -> pd.Series:
    """Коэффициент инфляции дисперсии: >5–10 — заметная мультиколлинеарность."""
    X = df.to_numpy(float)
    out = {}
    for j, col in enumerate(df.columns):
        others = np.column_stack([np.ones(len(X)), np.delete(X, j, axis=1)])
        beta, *_ = np.linalg.lstsq(others, X[:, j], rcond=None)
        resid = X[:, j] - others @ beta
        r2 = 1 - resid.var() / X[:, j].var()
        out[col] = 1 / (1 - r2) if r2 < 1 else np.inf
    return pd.Series(out, name="VIF")


def block_bootstrap_slope(years, y, block=5, n_boot=3000, level=0.95, seed=SEED):
    """Moving-block bootstrap наклона: учитывает, что соседние годы похожи
    (автокорреляция), поэтому ДИ честнее, чем при обычном bootstrap."""
    rng = np.random.default_rng(seed)
    years, y = np.asarray(years, float), np.asarray(y, float)
    n = len(y)
    n_blocks = int(np.ceil(n / block))
    starts = rng.integers(0, n - block + 1, size=(n_boot, n_blocks))
    idx = (starts[:, :, None] + np.arange(block)[None, None, :]).reshape(n_boot, -1)[:, :n]
    xb, yb = years[idx], y[idx]
    xc = xb - xb.mean(axis=1, keepdims=True)
    slopes = (xc * (yb - yb.mean(axis=1, keepdims=True))).sum(axis=1) / (xc ** 2).sum(axis=1)
    q = (1 - level) / 2
    return np.quantile(slopes * 10, q), np.quantile(slopes * 10, 1 - q), slopes * 10


def fmt_p(p) -> str:
    """p-value для текста: «< 0.0001» или «= 0.0123» (маленькие p не печатаем как 0)."""
    if p is None or np.isnan(p):
        return "—"
    return "< 0.0001" if p < 1e-4 else f"= {p:.4f}"


# ================= учёт автокорреляции =================
def lag1_autocorr(x) -> float:
    x = np.asarray(x, float) - np.nanmean(x)
    return float(np.sum(x[:-1] * x[1:]) / np.sum(x ** 2))


def effective_n(x, detrend=True) -> float:
    """Эффективный размер выборки при AR(1): n_eff = n·(1 − r1)/(1 + r1).
    Если соседние годы похожи (r1 > 0), «независимой» информации меньше, чем n.
    r1 считаем по ряду без линейного тренда — иначе сам тренд выглядел бы как «память»."""
    x = np.asarray(x, float)
    if detrend:
        t = np.arange(len(x))
        x = x - np.polyval(np.polyfit(t, x, 1), t)
    r1 = max(lag1_autocorr(x), 0.0)
    return len(x) * (1 - r1) / (1 + r1)


def welch_effective(a, b):
    """Welch t-test, где SE считается по эффективным n (поправка на автокорреляцию)."""
    a, b = np.asarray(a, float), np.asarray(b, float)
    na, nb = effective_n(a), effective_n(b)
    se = np.sqrt(a.var(ddof=1) / na + b.var(ddof=1) / nb)
    t = (b.mean() - a.mean()) / se
    df = max(min(na, nb) - 1, 1)
    return t, 2 * (1 - stats.t.cdf(abs(t), df)), na, nb


def _block_indices(rng, n, block, n_boot):
    n_blocks = int(np.ceil(n / block))
    starts = rng.integers(0, max(n - block + 1, 1), size=(n_boot, n_blocks))
    return (starts[:, :, None] + np.arange(block)[None, None, :]).reshape(n_boot, -1)[:, :n]


def block_bootstrap_diff_means(a, b, block=5, n_boot=5000, level=0.95, seed=SEED):
    """Moving-block bootstrap разницы средних двух периодов (каждый период — свой ряд годов)."""
    rng = np.random.default_rng(seed)
    a, b = np.asarray(a, float), np.asarray(b, float)
    ma = a[_block_indices(rng, len(a), block, n_boot)].mean(axis=1)
    mb = b[_block_indices(rng, len(b), block, n_boot)].mean(axis=1)
    diff = mb - ma
    q = (1 - level) / 2
    p_one_side = np.mean(diff <= 0) if b.mean() > a.mean() else np.mean(diff >= 0)
    return b.mean() - a.mean(), np.quantile(diff, q), np.quantile(diff, 1 - q), min(1.0, 2 * p_one_side), diff


def mann_kendall_modified(x, alpha_acf=0.05):
    """Модифицированный Mann–Kendall (Hamed & Rao, 1998): дисперсия S увеличивается
    с учётом значимой автокорреляции рангов ряда после удаления тренда Сена."""
    x = np.asarray(x, float)
    n = len(x)
    s, _, _, tau = mann_kendall(x)
    _, counts = np.unique(x, return_counts=True)
    var_s = (n * (n - 1) * (2 * n + 5) - np.sum(counts * (counts - 1) * (2 * counts + 5))) / 18
    t = np.arange(n, dtype=float)
    detr = x - sens_slope(t, x) * t
    ranks = stats.rankdata(detr) - (n + 1) / 2
    denom = np.sum(ranks ** 2)
    crit = stats.norm.ppf(1 - alpha_acf / 2) / np.sqrt(n)
    corr = 0.0
    for k in range(1, n - 2):
        rk = np.sum(ranks[:-k] * ranks[k:]) / denom
        if abs(rk) > crit:
            corr += (n - k) * (n - k - 1) * (n - k - 2) * rk
    factor = max(1 + 2 / (n * (n - 1) * (n - 2)) * corr, 1e-6)
    var_mod = var_s * factor
    z = (s - np.sign(s)) / np.sqrt(var_mod) if s != 0 else 0.0
    p = 2 * (1 - stats.norm.cdf(abs(z)))
    return s, z, p, tau, factor


def ols_hac(y, X, names, lags=None):
    """OLS с HAC-ошибками Ньюи–Уэста: SE устойчивы к автокорреляции и гетероскедастичности."""
    y, X = np.asarray(y, float), np.asarray(X, float)
    n, k = X.shape
    if lags is None:
        lags = int(np.floor(4 * (n / 100) ** (2 / 9)))
    xtx_inv = np.linalg.pinv(X.T @ X)
    beta = xtx_inv @ X.T @ y
    e = y - X @ beta
    Xe = X * e[:, None]
    S = Xe.T @ Xe
    for L in range(1, lags + 1):
        w = 1 - L / (lags + 1)
        G = Xe[L:].T @ Xe[:-L]
        S += w * (G + G.T)
    cov = xtx_inv @ S @ xtx_inv * n / (n - k)
    se = np.sqrt(np.diag(cov))
    tval = beta / se
    p = 2 * (1 - stats.t.cdf(np.abs(tval), n - k))
    tcrit = stats.t.ppf(0.975, n - k)
    return pd.DataFrame({"term": names, "coef": beta, "se_hac": se, "t": tval, "p_value": p,
                         "ci_low": beta - tcrit * se, "ci_high": beta + tcrit * se, "lags": lags})
