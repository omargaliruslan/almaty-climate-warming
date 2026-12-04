"""Пути проекта, которые работают на любом компьютере (лекция 12).

Никаких C:\\Users\\... — всё считается от корня репозитория.
"""

from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"
PROC = ROOT / "data" / "processed"
FIGURES = ROOT / "reports" / "figures"
REPORTS = ROOT / "reports"
DASHBOARD = ROOT / "dashboard"

# --- сырые данные (не редактируются руками) ---
RAW_JSON = RAW / "openmeteo_almaty_daily.json"
RAW_MANIFEST = RAW / "download_manifest.json"

# --- обработанные данные (только результат кода) ---
PROFILE = PROC / "profile_raw.csv"
META_JSON = PROC / "point_meta.json"
DAILY_RAW_CSV = PROC / "daily_raw_as_table.csv"
DAILY_CLEAN = PROC / "daily_clean.csv"
QUALITY = PROC / "quality.csv"
DIRTY_EXAMPLES = PROC / "dirty_examples.csv"
DAILY_FEATURES = PROC / "daily_features.csv"
NORMALS_DOY = PROC / "normals_1961_1990_by_doy.csv"
ANNUAL = PROC / "annual.csv"
SEASONAL = PROC / "seasonal_by_year.csv"
MONTHLY = PROC / "monthly.csv"
DECADE_SEASON_PIVOT = PROC / "pivot_decade_season.csv"
DESCRIPTIVE = PROC / "descriptive_stats.csv"
SEASONAL_TRENDS = PROC / "seasonal_trends.csv"
INSIGHTS = PROC / "insights.csv"
MK_TABLE = PROC / "mann_kendall.csv"
PERIOD_COMPARE = PROC / "period_comparison.csv"
ACCEL_TEST = PROC / "acceleration_test.csv"
DEPENDENCE = PROC / "dependence_diagnostics.csv"
REG_DIAG = PROC / "regression_diagnostics.csv"
REGRESSION_COEFS = PROC / "regression_coefs.csv"
REGRESSION_METRICS = PROC / "regression_metrics.csv"
CLASSIFICATION_METRICS = PROC / "classification_metrics.csv"
CONFUSION = PROC / "confusion_matrix.csv"
KPI = PROC / "kpi.csv"
SUMMARY_MD = REPORTS / "summary.md"
DASHBOARD_PPTX = DASHBOARD / "Almaty_Climate_Dashboard.pptx"
REPORT_DOCX = REPORTS / "Final_Report.docx"
REPORT_PDF = REPORTS / "Final_Report.pdf"


def ensure_output_dirs() -> None:
    for p in (RAW, PROC, FIGURES, DASHBOARD):
        p.mkdir(parents=True, exist_ok=True)
