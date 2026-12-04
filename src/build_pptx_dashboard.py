"""PPTX-дэшборд (16:9). Все числа читаются из data/processed/*.csv, рисунки — из reports/figures.

Запуск после Run All:  python src/build_pptx_dashboard.py
"""

from __future__ import annotations

import sys
from pathlib import Path

import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from src import paths as P  # noqa: E402
from src.stats_utils import fmt_p  # noqa: E402

from src.project_info import AUTHOR, GROUP, REPO_URL  # noqa: E402  (заполните в src/project_info.py)

NAVY = RGBColor(0x1B, 0x26, 0x31)
RED = RGBColor(0xC0, 0x39, 0x2B)
BLUE = RGBColor(0x24, 0x71, 0xA3)
GOLD = RGBColor(0xE5, 0x98, 0x66)
INK = RGBColor(0x1B, 0x26, 0x31)
MUTED = RGBColor(0x56, 0x65, 0x73)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
CARD = RGBColor(0xF4, 0xF6, 0xF7)
LINE = RGBColor(0xD5, 0xDB, 0xDF)
NOTE = RGBColor(0xFD, 0xED, 0xEC)
GREEN = RGBColor(0x1E, 0x84, 0x49)

W, H = Inches(13.333), Inches(7.5)
TOTAL = 9


def text(slide, l, t, w, h, s, size=12, bold=False, color=INK, align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(l, t, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    for i, line in enumerate(str(s).split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run()
        r.text = line
        r.font.size, r.font.bold, r.font.name = Pt(size), bold, "Calibri"
        r.font.color.rgb = color
    return box


def rect(slide, l, t, w, h, fill, line=None, shape=MSO_SHAPE.RECTANGLE):
    sh = slide.shapes.add_shape(shape, l, t, w, h)
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line
        sh.line.width = Pt(0.75)
    sh.shadow.inherit = False
    return sh


def header(slide, title, subtitle, page):
    rect(slide, 0, 0, W, Inches(0.78), NAVY)
    rect(slide, 0, Inches(0.78), W, Inches(0.05), RED)
    text(slide, Inches(0.35), Inches(0.08), Inches(11), Inches(0.4), title, 21, True, WHITE)
    text(slide, Inches(0.35), Inches(0.45), Inches(11), Inches(0.3), subtitle, 11, False, GOLD)
    text(slide, Inches(11.3), Inches(0.22), Inches(1.7), Inches(0.4), f"{page} / {TOTAL}", 12, True, WHITE, PP_ALIGN.RIGHT)
    rect(slide, 0, Inches(7.2), W, Inches(0.3), NAVY)
    text(slide, Inches(0.35), Inches(7.21), Inches(12.6), Inches(0.28),
         "ANL6301 · Open-Meteo / ERA5 · 1 строка = 1 день · числа из ноутбуков 01–05 (Run All)", 10, False, WHITE)


def kpi(slide, l, t, w, h, label, value, note, accent=RED):
    rect(slide, l, t, w, h, CARD, LINE, MSO_SHAPE.ROUNDED_RECTANGLE)
    rect(slide, l, t, Inches(0.08), h, accent)
    text(slide, l + Inches(0.2), t + Inches(0.08), w - Inches(0.3), Inches(0.3), label.upper(), 10, True, MUTED)
    text(slide, l + Inches(0.2), t + Inches(0.36), w - Inches(0.3), Inches(0.5), value, 24, True, NAVY)
    text(slide, l + Inches(0.2), t + Inches(0.9), w - Inches(0.3), Inches(0.4), note, 10, False, MUTED)


def insight(slide, t, s):
    rect(slide, Inches(0.35), t, Inches(12.65), Inches(0.55), NOTE, RED, MSO_SHAPE.ROUNDED_RECTANGLE)
    text(slide, Inches(0.5), t + Inches(0.1), Inches(12.4), Inches(0.45), s, 13, False, INK)


def pic(slide, name, l, t, w=None, h=None):
    path = P.FIGURES / name
    if path.exists():
        slide.shapes.add_picture(str(path), l, t, w, h)
    else:
        text(slide, l, t, Inches(4), Inches(0.4), f"[нет рисунка {name} — запустите ноутбуки]", 11, False, RED)


def table(slide, df, l, t, w, h, size=11):
    shp = slide.shapes.add_table(len(df) + 1, len(df.columns), l, t, w, h).table
    for j, c in enumerate(df.columns):
        cell = shp.cell(0, j)
        cell.text = str(c)
        cell.text_frame.paragraphs[0].runs[0].font.size = Pt(size)
        cell.text_frame.paragraphs[0].runs[0].font.bold = True
    for i, row in enumerate(df.itertuples(index=False), start=1):
        for j, v in enumerate(row):
            cell = shp.cell(i, j)
            cell.text = str(v)
            cell.text_frame.paragraphs[0].runs[0].font.size = Pt(size)


def build() -> Path:
    k = pd.read_csv(P.KPI).set_index("metric")["value"]
    kn = pd.read_csv(P.KPI).set_index("metric")["note"]
    q = pd.read_csv(P.QUALITY).set_index("metric")
    ins = pd.read_csv(P.INSIGHTS).set_index("item")
    reg = pd.read_csv(P.REGRESSION_METRICS)
    cls = pd.read_csv(P.CLASSIFICATION_METRICS)
    st = pd.read_csv(P.SEASONAL_TRENDS).set_index("season")
    import json
    meta = json.loads(P.META_JSON.read_text(encoding="utf-8")) if P.META_JSON.exists() else {}
    acc_p = float(k["accel_p_hac"])
    accel_txt = "ускорение подтверждено" if acc_p < 0.05 else "ускорение статистически не доказано"

    prs = Presentation()
    prs.slide_width, prs.slide_height = W, H
    blank = prs.slide_layouts[6]

    # 1. Титул и вопрос
    s = prs.slides.add_slide(blank)
    rect(s, 0, 0, W, H, NAVY)
    rect(s, Inches(0.6), Inches(3.55), Inches(2.5), Inches(0.06), RED)
    text(s, Inches(0.6), Inches(1.3), Inches(12), Inches(1.2), "Потепление климата в Алматы, " + str(k["period"]), 40, True, WHITE)
    text(s, Inches(0.6), Inches(2.5), Inches(12), Inches(1), "Насколько потеплело с 1940 года, ускоряется ли потепление\nи в какие сезоны оно сильнее?", 20, False, GOLD)
    text(s, Inches(0.6), Inches(3.9), Inches(12), Inches(1.6),
         "Заказчик (учебная роль): акимат г. Алматы — управление экологии и городское теплоснабжение.\n"
         "Зачем: планирование отопительного сезона, адаптация к жаре, городская среда.\n"
         "Методы: очистка → EDA → ДИ (block bootstrap, HAC) → тесты с учётом автокорреляции → регрессия → классификация.",
         15, False, WHITE)
    text(s, Inches(0.6), Inches(6.2), Inches(12), Inches(0.8), f"{AUTHOR} · {GROUP} · ANL6301 Introduction to Data Science\n{REPO_URL}", 13, False, GOLD)

    # 2. Данные и качество
    s = prs.slides.add_slide(blank)
    header(s, "Данные и их качество", "Open-Meteo Historical Weather API · реанализ ERA5 · лицензия CC BY 4.0", 2)
    text(s, Inches(0.4), Inches(1.05), Inches(6.2), Inches(3.6),
         f"• Период: {q.loc['period_start', 'after']} — {q.loc['period_end', 'after']}\n"
         f"• Одна строка = один день в ячейке ERA5 ({meta.get('latitude', '?')}° N, {meta.get('longitude', '?')}° E, "
         f"высота ячейки {meta.get('elevation', '?')} м; сетка ~25 км)\n"
         "• 13 дневных показателей: t max/min/mean, осадки, снег, ветер, радиация, код погоды\n"
         "• Загрузка: JSON из API, байт-в-байт в data/raw + SHA-256 и дата выгрузки\n\n"
         "Политика очистки (по порядку):\n"
         "1) имена → 2) типы → 3) дубликаты дат → 4) невозможные значения → NaN\n"
         "5) t_mean = (max+min)/2 с флагом → 6) min ≤ mean ≤ max\n"
         "7) выбросы IQR внутри месяца — только флаг: экстремумы и есть сигнал\n"
         "8) WMO-код → группа погоды → 9) флаг полного года", 13)
    cards = [("Строк до", q.loc["rows", "before"], "дней в сыром файле", BLUE),
             ("Строк после", q.loc["rows", "after"], "удалено без температуры: " + str(q.loc["rows_dropped_no_temp", "after"]), GREEN),
             ("Заполнено t_mean", q.loc["missing_t_mean_before", "after"], "из (max+min)/2, с флагом", GOLD),
             ("Флаг «выброс»", q.loc["t_outliers_iqr_flagged", "after"], "дней — оставлены в данных", RED)]
    for i, (lab, val, note, acc) in enumerate(cards):
        kpi(s, Inches(6.9 + (i % 2) * 3.1), Inches(1.1 + (i // 2) * 1.5), Inches(2.95), Inches(1.35), lab, str(val), note, acc)
    insight(s, Inches(6.4), "Реанализ — модельный продукт: грязи мало, но это не станция. Абсолютные значения ≠ метеостанция «Алматы», тренды — сопоставимы.")

    # 3. KPI
    s = prs.slides.add_slide(blank)
    header(s, "Как изменился климат: ключевые числа", "Базовый период ВМО 1961–1990 против последних 30 лет 1996–2025", 3)
    cards = [("Тренд", f"{float(k['trend_per_decade']):+.2f} °C", f"за 10 лет, 95% ДИ {k['trend_ci']}", RED),
             ("За весь период", f"{float(k['warming_total']):+.2f} °C", str(kn["warming_total"]), RED),
             ("Средняя t", f"{k['mean_1961_1990']} → {k['mean_1996_2025']}", "°C: 1961–1990 → 1996–2025", GOLD),
             ("Жаркие дни", f"{k['hot_days_base']} → {k['hot_days_recent']}", f"в год, ≥ 30 °C; ≥ 35 °C: {k['very_hot_days_base']} → {k['very_hot_days_recent']}", RED),
             ("Заморозки", f"{k['frost_days_base']} → {k['frost_days_recent']}", "дней в год, t_min < 0 °C", BLUE),
             ("Отопительные дни", f"{k['heating_days_base']} → {k['heating_days_recent']}", f"t_mean ≤ 8 °C; градусо-сутки {k['hdd_change_pct']}%", BLUE)]
    for i, (lab, val, note, acc) in enumerate(cards):
        kpi(s, Inches(0.35 + (i % 3) * 4.25), Inches(1.1 + (i // 3) * 1.55), Inches(4.05), Inches(1.4), lab, val, note, acc)
    pic(s, "03_warming_stripes.png", Inches(0.35), Inches(4.35), w=Inches(12.65))

    # 4. Тренд
    s = prs.slides.add_slide(blank)
    header(s, "Находка 1: среднегодовая температура растёт", "Линейный тренд, 10-летнее скользящее среднее", 4)
    pic(s, "02_annual_trend.png", Inches(0.35), Inches(1.0), h=Inches(4.6))
    insight(s, Inches(5.85), ins.loc["trend_annual", "conclusion_ru"])
    text(s, Inches(0.4), Inches(6.5), Inches(12.5), Inches(0.6),
         f"Модель с изломом: до 1980 {k['slope_pre1980']}, после {k['slope_post1980']} °C/10 лет; HAC p {fmt_p(acc_p)} → {accel_txt}. "
         "Корреляция с годом ≠ причина.", 12, False, MUTED)

    # 5. Сезоны (замена фильтра: срез по сезонам)
    s = prs.slides.add_slide(blank)
    header(s, "Находка 2: сезоны теплеют по-разному", "Срез «десятилетие × сезон» и скорость потепления по сезонам", 5)
    pic(s, "04_pivot_decade_season.png", Inches(0.35), Inches(1.0), h=Inches(5.0))
    pic(s, "12_seasonal_trends.png", Inches(6.3), Inches(1.2), w=Inches(6.7))
    seas = st.loc[["зима", "весна", "лето", "осень"]]
    text(s, Inches(6.4), Inches(4.75), Inches(6.6), Inches(1.3),
         "\n".join(f"{i}: {r.slope_decade:+.2f} °C/10 лет [{r.ci_low:+.2f}; {r.ci_high:+.2f}]" for i, r in seas.iterrows()), 12)
    insight(s, Inches(6.25), ins.loc["seasons", "conclusion_ru"])

    # 6. Экстремумы
    s = prs.slides.add_slide(blank)
    pcs = pd.read_csv(P.PERIOD_COMPARE).set_index("variable")["significant_bonf"]
    parts = []
    if pcs["heating_days"]:
        parts.append("отопительный сезон короче")
    if pcs["hot_days"]:
        parts.append("жарких дней больше")
    if pcs["frost_days"]:
        parts.append("заморозков меньше")
    title6 = "Находка 3: " + (", ".join(parts) if parts else "сдвиги в экстремумах пока в пределах изменчивости")
    header(s, title6[:70], "Число дней в году по порогам; значимость — сравнение 30-летних периодов с поправками", 6)
    pic(s, "06_extremes_per_year.png", Inches(0.35), Inches(1.0), w=Inches(7.1))
    pcmp = pd.read_csv(P.PERIOD_COMPARE)
    tbl = pcmp[["label", "mean_1961_1990", "mean_1996_2025", "ci_low", "ci_high"]].copy()
    tbl["95% ДИ разницы"] = tbl.apply(lambda r: f"{r.ci_low:+.1f}…{r.ci_high:+.1f}", axis=1)
    tbl = tbl[["label", "mean_1961_1990", "mean_1996_2025", "95% ДИ разницы"]].round(1)
    tbl.columns = ["показатель (в год)", "1961–1990", "1996–2025", "95% ДИ разницы"]
    table(s, tbl, Inches(7.65), Inches(1.05), Inches(5.35), Inches(3.2), 9)
    insight(s, Inches(5.85), ins.loc["test_hot_days", "conclusion_ru"])
    text(s, Inches(0.4), Inches(6.5), Inches(12.5), Inches(0.6),
         f"Сравниваем годовые счётчики (1 год = 1 наблюдение), ДИ — block bootstrap. Градусо-сутки отопления (Eurostat): "
         f"{k['hdd_change_pct']}%. Снег за зиму: {k['snow_winter_base']} → {k['snow_winter_recent']} см (подробно — отчёт, гл. 6.8).",
         11, False, MUTED)

    # 7. Тесты
    s = prs.slides.add_slide(blank)
    header(s, "Проверка гипотез (α = 0.05)", "p-value — не вероятность того, что H0 верна", 7)
    tests = [("Welch (n_eff) + block bootstrap", "test_periods", "H0: средняя t 1961–1990 = 1996–2025"),
             ("Mann–Kendall (Hamed–Rao)", "test_mann_kendall", "H0: нет монотонного тренда"),
             ("Излом тренда в 1980, HAC", "acceleration", "H0: наклон до и после 1980 одинаков")]
    for i, (name, key, h0) in enumerate(tests):
        r = ins.loc[key]
        l = Inches(0.35 + i * 4.25)
        rect(s, l, Inches(1.1), Inches(4.05), Inches(4.8), CARD, LINE, MSO_SHAPE.ROUNDED_RECTANGLE)
        rect(s, l, Inches(1.1), Inches(4.05), Inches(0.08), RED if r.p_value < 0.05 else BLUE)
        text(s, l + Inches(0.2), Inches(1.3), Inches(3.7), Inches(0.4), name, 17, True, NAVY)
        text(s, l + Inches(0.2), Inches(1.8), Inches(3.7), Inches(0.6), h0, 12, False, MUTED)
        text(s, l + Inches(0.2), Inches(2.5), Inches(3.7), Inches(0.9),
             f"статистика = {r.statistic:.2f}\np {fmt_p(r.p_value)}\n{r.effect_name} = {float(r.effect):.2f}", 13, True, INK)
        text(s, l + Inches(0.2), Inches(3.75), Inches(3.7), Inches(2.1), r.conclusion_ru, 12)
    insight(s, Inches(6.15), "Дни и годы автокоррелированы → классические p занижены. Поэтому: годовые данные, эффективный n, HAC, block bootstrap.")

    # 8. Модели
    s = prs.slides.add_slide(blank)
    header(s, "Модели против простого правила", "Временной split: train 1940–2009, test 2010–2025", 8)
    r_tab = reg[["model", "rmse", "mae", "r2"]].round(2)
    c_tab = cls[["model", "precision", "recall", "f1", "roc_auc"]].round(2).fillna("—")
    text(s, Inches(0.35), Inches(1.0), Inches(6.3), Inches(0.4), "Регрессия: месячная t, °C", 14, True, NAVY)
    table(s, r_tab, Inches(0.35), Inches(1.4), Inches(6.3), Inches(1.8), 10)
    text(s, Inches(6.8), Inches(1.0), Inches(6.2), Inches(0.4), "Классификация: «тёплый день» к норме", 14, True, NAVY)
    table(s, c_tab, Inches(6.8), Inches(1.4), Inches(6.2), Inches(1.8), 10)
    pic(s, "14_regression_test_residuals.png", Inches(0.35), Inches(3.4), w=Inches(6.3))
    pic(s, "15_classification.png", Inches(6.8), Inches(3.55), w=Inches(6.2))
    insight(s, Inches(6.4), f"Норма прошлого занижает температуру новых лет: RMSE {k['reg_baseline_rmse']} → {k['reg_best_rmse']} °C. "
                            "Классификатор — не прогноз: признаки известны только по факту дня.")

    # 9. Рекомендации и ограничения
    s = prs.slides.add_slide(blank)
    header(s, "Что делать заказчику и чему не верить", "Выводы, ограничения, воспроизводимость", 9)
    recs = [
        f"Планировать по свежей базе (1991–2020 / последние 30 лет), а не по 1961–1990: разница {k['diff_periods']} °C.",
        f"Пересчитать отопительный сезон: отопительных дней {k['heating_days_base']} → {k['heating_days_recent']} в год.",
        (f"Готовить город к жаре: жарких дней {k['hot_days_base']} → {k['hot_days_recent']} в год (озеленение, графики работ, здравоохранение)."
         if pcs["hot_days"] else
         f"Мониторить жару: {k['hot_days_base']} → {k['hot_days_recent']} жарких дней в год, рост пока не доказан статистически."),
        (f"Закладывать темп после 1980 ≈ {k['slope_post1980']} °C/10 лет, а не средний {k['trend_per_decade']} (не экстраполировать далеко)."
         if acc_p < 0.05 else
         f"Закладывать продолжение тренда ≈ {k['trend_per_decade']} °C/10 лет в среднесрочные планы (не экстраполировать далеко)."),
    ]
    for i, r in enumerate(recs):
        rect(s, Inches(0.35), Inches(1.05 + i * 0.75), Inches(0.55), Inches(0.55), RED, None, MSO_SHAPE.OVAL)
        text(s, Inches(0.35), Inches(1.13 + i * 0.75), Inches(0.55), Inches(0.4), str(i + 1), 16, True, WHITE, PP_ALIGN.CENTER)
        text(s, Inches(1.1), Inches(1.12 + i * 0.75), Inches(11.8), Inches(0.6), r, 15)
    rect(s, Inches(0.35), Inches(4.1), Inches(12.65), Inches(2.25), CARD, LINE, MSO_SHAPE.ROUNDED_RECTANGLE)
    text(s, Inches(0.55), Inches(4.15), Inches(12.3), Inches(2.2),
         "Чему не верить:\n"
         "• ERA5 — сетка ~25 км, рельеф сглажен: абсолютные значения отличаются от станции, тренд — надёжнее.\n"
         "• Одна ячейка ≠ весь город: районы (центр, предгорья, север) могут различаться на градусы.\n"
         "• Ряд до 1950-х опирается на меньшее число наблюдений → выше неопределённость начала ряда.\n"
         "• Классификатор не прогнозирует погоду: он использует наблюдения того же дня.\n"
         "• Автокорреляция занижает p-value; линейный тренд — упрощение (климат не обязан расти линейно).\n"
         "• Тренд описывает прошлое; экстраполировать его далеко в будущее нельзя.", 12)
    text(s, Inches(0.4), Inches(6.35), Inches(12.5), Inches(0.7),
         f"Код и данные: {REPO_URL} · воспроизведение: pip install -r requirements.txt → python src/run_notebooks.py --all",
         12, True, NAVY)

    P.DASHBOARD.mkdir(parents=True, exist_ok=True)
    prs.save(P.DASHBOARD_PPTX)
    print("saved", P.DASHBOARD_PPTX.relative_to(P.ROOT))
    return P.DASHBOARD_PPTX


if __name__ == "__main__":
    build()
