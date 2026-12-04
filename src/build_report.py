"""Аналитический отчёт (DOCX + PDF) по главам из инструкции к финальному проекту.

Запуск после Run All:  python src/build_report.py
Все числа и рисунки берутся из data/processed/ и reports/figures/ — поэтому они
совпадают с ноутбуками и дэшбордом. Текст интерпретаций формулируется по
результатам (например, «ускорение доказано / не доказано»), но его нужно
перечитать и при необходимости дописать своими словами.

Если установлен LibreOffice (soffice), отчёт конвертируется в PDF, а оглавление
заполняется номерами страниц (два прохода). Без LibreOffice: откройте DOCX в Word,
правый клик по оглавлению → «Обновить поле», затем «Сохранить как PDF».
"""

from __future__ import annotations

import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import numpy as np
import pandas as pd
from docx import Document
from docx.enum.section import WD_ORIENT  # noqa: F401
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from src import paths as P  # noqa: E402
from src import project_info as INFO  # noqa: E402
from src.features import (BASE_END, BASE_START, CDD_REF, CDD_THRESHOLD, HDD_REF, HDD_THRESHOLD,  # noqa: E402
                          HEATING_TMEAN, HOT_TMAX, RECENT_END, RECENT_START, SUMMER_TMAX, VERY_HOT_TMAX)
from src.stats_utils import fmt_p  # noqa: E402

FONT = "Times New Roman"
ACCENT = RGBColor(0x1B, 0x26, 0x31)


# ======================================================================
# Загрузка результатов
# ======================================================================
def load() -> dict:
    need = [P.KPI, P.QUALITY, P.INSIGHTS, P.ANNUAL, P.PERIOD_COMPARE, P.MK_TABLE, P.ACCEL_TEST,
            P.SEASONAL_TRENDS, P.REGRESSION_METRICS, P.CLASSIFICATION_METRICS, P.REG_DIAG, P.DEPENDENCE]
    missing = [p.name for p in need if not p.exists()]
    if missing:
        raise SystemExit(f"Нет результатов {missing}. Сначала: python src/run_notebooks.py")
    d = {
        "kpi": pd.read_csv(P.KPI).set_index("metric")["value"],
        "quality": pd.read_csv(P.QUALITY).set_index("metric"),
        "ins": pd.read_csv(P.INSIGHTS).set_index("item"),
        "annual": pd.read_csv(P.ANNUAL),
        "seasonal": pd.read_csv(P.SEASONAL),
        "pcmp": pd.read_csv(P.PERIOD_COMPARE),
        "mk": pd.read_csv(P.MK_TABLE),
        "acc": pd.read_csv(P.ACCEL_TEST).set_index("metric")["value"],
        "st": pd.read_csv(P.SEASONAL_TRENDS).set_index("season"),
        "reg": pd.read_csv(P.REGRESSION_METRICS),
        "coefs": pd.read_csv(P.REGRESSION_COEFS),
        "cls": pd.read_csv(P.CLASSIFICATION_METRICS),
        "cm": pd.read_csv(P.CONFUSION, index_col=0),
        "diag": pd.read_csv(P.REG_DIAG).set_index("metric")["value"],
        "dep": pd.read_csv(P.DEPENDENCE).set_index("metric")["value"],
        "profile": pd.read_csv(P.PROFILE, index_col=0),
        "dirty": pd.read_csv(P.DIRTY_EXAMPLES),
        "pivot": pd.read_csv(P.DECADE_SEASON_PIVOT, index_col=0),
        "desc": pd.read_csv(P.DESCRIPTIVE, index_col=[0, 1]),
        "meta": json.loads(P.META_JSON.read_text(encoding="utf-8")) if P.META_JSON.exists() else {},
        "manifest": json.loads(P.RAW_MANIFEST.read_text(encoding="utf-8")) if P.RAW_MANIFEST.exists() else {},
    }
    daily = pd.read_csv(P.DAILY_FEATURES, usecols=["era", "t_mean"])
    d["era_means"] = daily.groupby("era")["t_mean"].mean()
    mon = pd.read_csv(P.MONTHLY)
    mb = mon.loc[mon.year.between(BASE_START, BASE_END)].groupby("month")["t_mean"].mean()
    mr = mon.loc[mon.year.between(RECENT_START, RECENT_END)].groupby("month")["t_mean"].mean()
    d["month_diff"] = mr - mb
    return d


def num(x, nd=2, sign=False):
    try:
        x = float(x)
    except (TypeError, ValueError):
        return str(x)
    if np.isnan(x):
        return "—"
    s = f"{x:+.{nd}f}" if sign else f"{x:.{nd}f}"
    return s.replace("-", "−")


# ======================================================================
# Оформление документа
# ======================================================================
class Report:
    def __init__(self):
        self.doc = Document()
        self.fig_n = 0
        self.tab_n = 0
        self.headings: list[tuple[int, str]] = []
        sec = self.doc.sections[0]
        sec.page_height, sec.page_width = Cm(29.7), Cm(21.0)
        sec.left_margin = sec.right_margin = Cm(2.5)
        sec.top_margin = sec.bottom_margin = Cm(2.0)
        st = self.doc.styles["Normal"]
        st.font.name, st.font.size = FONT, Pt(11.5)
        st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
        st.paragraph_format.space_after = Pt(4)
        st.paragraph_format.line_spacing = 1.1
        for lvl, size in [(1, 16), (2, 13), (3, 12)]:
            h = self.doc.styles[f"Heading {lvl}"]
            h.font.name, h.font.size, h.font.bold = FONT, Pt(size), True
            h.font.color.rgb = ACCENT
            h.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
            h.paragraph_format.space_before = Pt(12 if lvl > 1 else 0)
            h.paragraph_format.space_after = Pt(6)
            h.paragraph_format.keep_with_next = True
        self._page_numbers()

    def _page_numbers(self):
        p = self.doc.sections[0].footer.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        for tag, text in [("begin", None), (None, "PAGE"), ("end", None)]:
            if tag:
                el = OxmlElement("w:fldChar")
                el.set(qn("w:fldCharType"), tag)
            else:
                el = OxmlElement("w:instrText")
                el.set(qn("xml:space"), "preserve")
                el.text = text
            run._r.append(el)
        self.doc.sections[0].different_first_page_header_footer = True

    # --- элементы ---
    def h(self, text, level=1, new_page=False):
        self.headings.append((level, text))
        hd = self.doc.add_heading(text, level=level)
        if new_page:  # разрыв как свойство заголовка — не создаёт пустых страниц
            hd.paragraph_format.page_break_before = True
        return hd

    def p(self, text, bold=False, italic=False, align=None, size=None, after=None):
        para = self.doc.add_paragraph()
        para.paragraph_format.alignment = align if align is not None else WD_ALIGN_PARAGRAPH.JUSTIFY
        # **жирный** внутри строки
        for i, chunk in enumerate(re.split(r"\*\*", text)):
            if not chunk:
                continue
            r = para.add_run(chunk)
            r.bold = bold or (i % 2 == 1)
            r.italic = italic
            if size:
                r.font.size = Pt(size)
        if after is not None:
            para.paragraph_format.space_after = Pt(after)
        return para

    def bullets(self, items, style="List Bullet"):
        numbered = style == "List Number"
        for n, it in enumerate(items, start=1):
            if numbered:  # ручная нумерация: каждый список начинается с 1
                para = self.doc.add_paragraph()
                para.paragraph_format.left_indent = Cm(0.9)
                para.paragraph_format.first_line_indent = Cm(-0.6)
                para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                para.add_run(f"{n}. ")
            else:
                para = self.doc.add_paragraph(style=style)
            for i, chunk in enumerate(re.split(r"\*\*", it)):
                if chunk:
                    para.add_run(chunk).bold = i % 2 == 1
            para.paragraph_format.space_after = Pt(2)

    def page_break(self):
        self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    def figure(self, name, title, source, width_cm=16.0):
        path = P.FIGURES / name
        if not path.exists():
            self.p(f"[нет рисунка {name}]", italic=True)
            return 0
        self.fig_n += 1
        para = self.doc.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para.paragraph_format.keep_with_next = True
        para.add_run().add_picture(str(path), width=Cm(width_cm))
        cap = self.doc.add_paragraph()
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = cap.add_run(f"Рисунок {self.fig_n}. {title}")
        r.bold, r.font.size = True, Pt(10)
        r2 = cap.add_run(f"; {source}")
        r2.italic, r2.font.size = True, Pt(10)
        return self.fig_n

    def table(self, df: pd.DataFrame, title, source, size=9, col_widths=None):
        self.tab_n += 1
        cap = self.doc.add_paragraph()
        cap.paragraph_format.keep_with_next = True
        r = cap.add_run(f"Таблица {self.tab_n}. {title}")
        r.bold, r.font.size = True, Pt(10)
        r2 = cap.add_run(f"; {source}")
        r2.italic, r2.font.size = True, Pt(10)
        t = self.doc.add_table(rows=len(df) + 1, cols=len(df.columns))
        t.style = "Table Grid"
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        for j, c in enumerate(df.columns):
            cell = t.cell(0, j)
            cell.text = str(c)
            run = cell.paragraphs[0].runs[0]
            run.bold, run.font.size = True, Pt(size)
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:fill"), "E8ECEF")
            cell._tc.get_or_add_tcPr().append(shd)
        for i, row in enumerate(df.itertuples(index=False), start=1):
            for j, v in enumerate(row):
                cell = t.cell(i, j)
                cell.text = "" if (isinstance(v, float) and np.isnan(v)) else str(v)
                for para in cell.paragraphs:
                    para.paragraph_format.space_after = Pt(0)
                    for run in para.runs:
                        run.font.size = Pt(size)
        if col_widths:
            t.autofit = False
            layout = OxmlElement("w:tblLayout")
            layout.set(qn("w:type"), "fixed")
            t._tbl.tblPr.append(layout)
            for j, w in enumerate(col_widths):
                t.columns[j].width = Cm(w)
                for row in t.rows:
                    row.cells[j].width = Cm(w)
        for row in t.rows[:-1] if len(t.rows) <= 12 else t.rows[:2]:
            for cell in row.cells:
                for para in cell.paragraphs:
                    para.paragraph_format.keep_with_next = True
        self.doc.add_paragraph().paragraph_format.space_after = Pt(2)
        return self.tab_n

    def toc(self, entries=None):
        """Статическое оглавление (с номерами страниц после 2-го прохода) или поле TOC Word."""
        self.headings.append((0, "__TOC__"))
        title = self.doc.add_paragraph()
        title.paragraph_format.page_break_before = True
        r = title.add_run("Оглавление")
        r.bold, r.font.size = True, Pt(16)
        r.font.color.rgb = ACCENT
        if entries:
            for level, text, page in entries:
                para = self.doc.add_paragraph()
                para.paragraph_format.left_indent = Cm(0.8 * (level - 1))
                para.paragraph_format.space_after = Pt(1)
                tabs = para.paragraph_format.tab_stops
                from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
                tabs.add_tab_stop(Cm(16), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
                run = para.add_run(f"{text}\t{page}")
                run.font.size = Pt(11 if level > 1 else 12)
                run.bold = level == 1
        else:
            para = self.doc.add_paragraph()
            run = para.add_run()
            for tag, text in [("begin", None), (None, 'TOC \\o "1-2" \\h \\z \\u'), ("separate", None)]:
                if tag:
                    el = OxmlElement("w:fldChar")
                    el.set(qn("w:fldCharType"), tag)
                else:
                    el = OxmlElement("w:instrText")
                    el.set(qn("xml:space"), "preserve")
                    el.text = text
                run._r.append(el)
            para.add_run("Оглавление обновится в Word: правый клик → «Обновить поле».").italic = True
            end = OxmlElement("w:fldChar")
            end.set(qn("w:fldCharType"), "end")
            para.add_run()._r.append(end)

    def save(self, path):
        self.doc.save(path)


# ======================================================================
# Содержание отчёта
# ======================================================================
def write(R: Report, d: dict, toc_entries=None):
    k, q, ins, annual = d["kpi"], d["quality"], d["ins"], d["annual"]
    pc = d["pcmp"].set_index("variable")
    mk = d["mk"].set_index("variable")
    acc, st, diag, dep = d["acc"], d["st"], d["diag"], d["dep"]
    meta, man = d["meta"], d["manifest"]
    reg, cls = d["reg"], d["cls"]
    four = st.loc[["зима", "весна", "лето", "осень"]]
    fastest, slowest = four["slope_decade"].idxmax(), four["slope_decade"].idxmin()
    accel_ok = float(acc["p_hac"]) < 0.05 and float(acc["change_per_decade"]) > 0
    period_ok = float(ins.loc["test_periods", "p_value"]) < 0.05 and float(ins.loc["test_periods", "ci_low"]) > 0
    y0, y1 = int(annual.year.min()), int(annual.year.max())
    trend = ins.loc["trend_annual"]
    best_reg = reg.iloc[1:].sort_values("rmse").iloc[0]
    base_reg = reg.iloc[0]
    best_cls = cls.iloc[2:].sort_values("f1", ascending=False).iloc[0]
    warm_years = sorted(annual.nlargest(10, "t_anom")["year"].astype(int).tolist())
    n_recent_in_top = sum(y >= RECENT_START for y in warm_years)

    # ---------------- Титульный лист ----------------
    for line, size, bold, after in [
        (INFO.UNIVERSITY, 13, False, 2), (INFO.COURSE, 13, False, 60),
        ("ФИНАЛЬНЫЙ ПРОЕКТ", 14, True, 6), ("Аналитический отчёт", 13, False, 24),
        (INFO.TITLE, 18, True, 70)]:
        R.p(line, bold=bold, align=WD_ALIGN_PARAGRAPH.CENTER, size=size, after=after)
    for line in [f"Выполнил: {INFO.AUTHOR}", INFO.GROUP, f"E-mail: {INFO.EMAIL}"] + ([INFO.TEACHER] if INFO.TEACHER else []) + [
                 f"Дата сдачи: {INFO.SUBMISSION_DATE}", "",
                 "Источник данных: Open-Meteo Historical Weather API (реанализ ERA5, ECMWF / Copernicus), CC BY 4.0",
                 f"Репозиторий: {INFO.REPO_URL}"]:
        R.p(line, align=WD_ALIGN_PARAGRAPH.LEFT, size=12, after=2)
    R.p("Алматы, 2026", align=WD_ALIGN_PARAGRAPH.CENTER, size=12).paragraph_format.space_before = Pt(70)

    # ---------------- Аннотация ----------------
    R.h("Аннотация", new_page=True)
    R.p(f"Проект отвечает на вопрос, насколько потеплело в Алматы с 1940 года, ускоряется ли потепление и в какие сезоны "
        f"оно сильнее. Использованы дневные данные реанализа ERA5 из Open-Meteo Historical Weather API за {y0}–{y1} гг. "
        f"({k['n_days']} дней, 13 показателей; одна строка — один день). Данные проверены на дубликаты, пропуски, физически "
        f"невозможные значения и согласованность; экстремумы помечены, но не удалены. Построены годовые, сезонные и месячные "
        f"агрегаты, индексы жары, заморозков и отопления. Поскольку климатические ряды автокоррелированы, доверительные "
        f"интервалы и тесты рассчитаны с поправками: block bootstrap, ошибки Ньюи–Уэста (HAC), t-тест с эффективным размером "
        f"выборки и модифицированный тест Манна–Кендалла.")
    R.p(f"Среднегодовая температура растёт на **{num(trend.statistic)} °C за 10 лет** (95% ДИ {num(trend.ci_low)}…{num(trend.ci_high)}), "
        f"что за период составляет около {num(k['warming_total'])} °C. Последние 30 лет ({RECENT_START}–{RECENT_END}) "
        f"{'теплее' if period_ok else 'не отличаются статистически от'} базового периода ВМО {BASE_START}–{BASE_END} "
        f"(разница {num(k['diff_periods'], sign=True)} °C, 95% ДИ {k['diff_periods_ci']}). Жарких дней (≥ 30 °C) стало "
        f"{k['hot_days_base']} → {k['hot_days_recent']} в год, дней с заморозком {k['frost_days_base']} → {k['frost_days_recent']}, "
        f"отопительных дней {k['heating_days_base']} → {k['heating_days_recent']} (значимо изменились: "
        f"{', '.join(pc.loc[pc.significant_bonf, 'label']) or 'ни один из счётчиков'}). Ускорение после 1980 года "
        f"{'подтверждается' if accel_ok else 'статистически не доказано'}: наклон до 1980 — {num(k['slope_pre1980'], sign=True)}, "
        f"после — {num(k['slope_post1980'], sign=True)} °C за 10 лет (p {fmt_p(float(acc['p_hac']))}). "
        f"Регрессия по месяцам снижает RMSE по сравнению с «нормой месяца» с {num(base_reg.rmse)} до {num(best_reg.rmse)} °C. "
        f"Главный вывод для города: планировать отопление, жару и инфраструктуру по свежей климатической базе, а не по нормам середины XX века.")

    # ---------------- Оглавление ----------------
    R.toc(toc_entries)

    # ---------------- Глава 1 ----------------
    R.h("1. Постановка задачи", new_page=True)
    R.h("1.1. Контекст и заказчик", 2)
    R.p("Алматы — крупнейший город Казахстана, расположенный в предгорьях Заилийского Алатау. От температуры зависят "
        "продолжительность отопительного сезона и нагрузка на теплоснабжение, риски жары для здоровья горожан, "
        "снежный покров и водный режим. Если климат меняется, нормы и планы, рассчитанные по данным середины XX века, "
        "систематически ошибаются.")
    R.p("Заказчик (учебная роль): акимат г. Алматы — управление экологии и окружающей среды — и городская "
        "теплоснабжающая организация. Им нужна количественная, проверяемая оценка: сколько градусов, с какой скоростью, "
        "в какие сезоны и как это отражается на числе жарких, морозных и отопительных дней.")
    R.h("1.2. Исследовательский вопрос и подвопросы", 2)
    R.p("**Главный вопрос:** насколько потеплело в Алматы с 1940 года, ускоряется ли потепление и в какие сезоны оно сильнее?")
    R.bullets([
        "Какова скорость потепления (°C за 10 лет) и её 95% доверительный интервал с учётом автокорреляции?",
        f"Отличается ли средняя температура последних 30 лет ({RECENT_START}–{RECENT_END}) от базового периода ВМО {BASE_START}–{BASE_END}?",
        "Ускорилось ли потепление после 1980 года и какой сезон теплеет быстрее?",
        "Как изменилось число жарких (≥ 30 °C) и очень жарких (≥ 35 °C) дней, заморозков, отопительных дней и снега зимой?",
    ], style="List Number")
    R.h("1.3. Целевая переменная, единица анализа, критерий успеха", 2)
    R.p("Целевая переменная — среднесуточная температура воздуха на 2 м (t_mean, °C) и её годовые и сезонные средние. "
        "Единица наблюдения в исходных данных — **один день**; для статистических тестов основная единица — **один год** "
        "(годовые средние и счётчики), потому что дни сильно зависимы друг от друга.")
    R.p("Полезный результат: (1) оценка тренда с честным доверительным интервалом; (2) сравнение периодов в °C и в днях "
        "в году, понятное заказчику; (3) модель, которая объясняет месячную температуру лучше «климатической нормы прошлого»; "
        "(4) 3–5 практических рекомендаций.")
    R.h("1.4. Что сознательно не изучается", 2)
    R.bullets([
        "Причины потепления (парниковые газы, урбанизация, «остров тепла») — данные позволяют описать изменение, но не доказать причину.",
        "Различия между районами города: используется одна ячейка реанализа (~25 км).",
        "Прогноз погоды на завтра и климатические сценарии будущего.",
        "Качество воздуха, влажность и другие переменные, не связанные напрямую с вопросом.",
    ])

    # ---------------- Глава 2 ----------------
    R.h("2. Данные и импорт", new_page=True)
    R.h("2.1. Источник, лицензия, период, объём", 2)
    lat, lon, elev = meta.get("latitude", "—"), meta.get("longitude", "—"), meta.get("elevation", "—")
    R.p(f"Источник — Open-Meteo Historical Weather API (https://open-meteo.com/en/docs/historical-weather-api), "
        f"модель задана явно: ERA5 (реанализ ECMWF, программа Copernicus). Одна модель на весь период выбрана, чтобы ряд был "
        f"однородным: режим best_match подмешивает другие продукты, что может дать «ступеньку» в данных. Лицензия данных — "
        f"CC BY 4.0 (обязательна ссылка на Open-Meteo и Copernicus / ERA5).")
    R.p(f"Запрошенная точка — центр Алматы ({man.get('params', {}).get('latitude', '—')}° N, "
        f"{man.get('params', {}).get('longitude', '—')}° E). API вернул координаты **ячейки сетки ERA5**: {lat}° N, {lon}° E, "
        f"высота {elev} м. Именно для этой ячейки и получены значения. Период: {q.loc['period_start', 'before']} — "
        f"{q.loc['period_end', 'before']}, только полные годы. Дата выгрузки (UTC): {man.get('downloaded_at_utc', '—')}; "
        f"SHA-256 сырого файла: {str(man.get('sha256', '—'))[:16]}…")
    prof = d["profile"]
    R.p(f"Объём до очистки: **{q.loc['rows', 'before']} строк × {len(prof)} столбцов**. **Одна строка равна одному календарному дню** "
        f"в ячейке ERA5 над центром Алматы; ключ — дата (уникальна, пропущенных дат календаря: {q.loc['missing_calendar_days', 'after']}).")
    R.h("2.2. Словарь переменных", 2)
    dict_rows = [
        ("time → date", "дата", "—", "календарный день (местное время Asia/Almaty)"),
        ("weather_code → wcode", "целое", "код WMO", "преобладающий тип погоды за день"),
        ("temperature_2m_max/min/mean → t_max/t_min/t_mean", "число", "°C", "максимум, минимум и среднее за сутки на 2 м"),
        ("apparent_temperature_mean → t_apparent", "число", "°C", "«ощущаемая» температура (ветер, влажность)"),
        ("precipitation_sum / rain_sum → precip_mm / rain_mm", "число", "мм", "сумма осадков / дождя за день"),
        ("snowfall_sum → snow_cm", "число", "см", "сумма снегопада за день"),
        ("precipitation_hours → precip_hours", "число", "ч", "число часов с осадками"),
        ("wind_speed_10m_max → wind_max_kmh", "число", "км/ч", "максимальная скорость ветра на 10 м"),
        ("wind_direction_10m_dominant → wind_dir_deg", "число", "°", "преобладающее направление ветра"),
        ("shortwave_radiation_sum → radiation_mj", "число", "МДж/м²", "суммарная коротковолновая радиация"),
        ("et0_fao_evapotranspiration → et0_mm", "число", "мм", "эталонная эвапотранспирация FAO (считается по температуре)"),
    ]
    R.table(pd.DataFrame(dict_rows, columns=["поле API → в проекте", "тип", "единицы", "смысл"]),
            "Словарь переменных", "src/clean.py (RENAME), notebook 01_ingest_profile.ipynb", 9, [6.0, 1.6, 1.8, 6.6])
    R.h("2.3. Импорт и первичный профиль", 2)
    R.p("Данные загружены скриптом src/download_data.py: ответ API в формате JSON сохранён в data/raw/ байт-в-байт, рядом — "
        "манифест с URL, параметрами, датой выгрузки и контрольной суммой SHA-256. Ноутбук 01 проверяет контрольную сумму, "
        "переводит JSON в DataFrame (pandas), строит профиль и для демонстрации второго формата экспортирует таблицу в CSV "
        "с проверкой «запись → чтение» без потерь.")
    prof_tbl = prof.reset_index().rename(columns={"index": "column"})
    prof_tbl = prof_tbl[[c for c in ["column", "dtype", "n_missing", "share_missing", "n_unique", "min", "max"] if c in prof_tbl]]
    for c in ["min", "max"]:
        if c in prof_tbl:
            prof_tbl[c] = pd.to_numeric(prof_tbl[c], errors="coerce").round(2)
    prof_tbl.columns = [c if c != prof_tbl.columns[0] else "столбец" for c in prof_tbl.columns]
    R.table(prof_tbl, "Профиль сырых данных: типы, пропуски, уникальные значения, диапазоны",
            "notebook 01_ingest_profile.ipynb → data/processed/profile_raw.csv", 6.6)
    top_miss = prof["share_missing"].astype(float).sort_values(ascending=False)
    R.p(f"Максимальная доля пропусков — {top_miss.iloc[0]:.3%} (столбец {top_miss.index[0]}). Дата хранится строкой формата "
        f"ГГГГ-ММ-ДД, её нужно привести к типу datetime; остальные показатели числовые. Диапазоны значений (min/max) "
        f"проверяются на физическую правдоподобность в главе 3.")

    # ---------------- Глава 3 ----------------
    R.h("3. Очистка и качество данных", new_page=True)
    R.p("Порядок операций важен: например, если сначала заполнить пропуски, а потом искать физически невозможные значения, "
        "ошибочное значение может «перетечь» в заполнение. Политика реализована в src/clean.py и выполняется в ноутбуке 02.")
    R.bullets([
        "**Переименование** столбцов: убираем единицы и суффиксы модели (temperature_2m_mean → t_mean).",
        "**Типы:** дата → datetime, показатели → float, код погоды → Int64 (целое с поддержкой пропусков).",
        "**Дубликаты** по ключу date: удалить, оставить первую запись; проверить пропущенные даты календаря.",
        "**Физически невозможные значения** (например, t > 50 °C, осадки < 0) → NaN; строка не удаляется.",
        "**Пропуски:** t_mean восстанавливается как (t_max + t_min)/2 с флагом t_mean_filled; если температуры нет вовсе — строка "
        "удаляется (целевая неизвестна). Прочие признаки не заполняются: модели используют SimpleImputer внутри Pipeline.",
        "**Согласованность** t_min ≤ t_mean ≤ t_max — флаг temp_inconsistent.",
        "**Выбросы:** правило IQR (1.5·IQR) внутри каждого календарного месяца, только флаг. Глобальное IQR пометило бы всю зиму; "
        "удалять экстремумы нельзя — они и есть сигнал изменения климата.",
        "**Несогласованные метки:** числовой WMO-код → группа погоды (clear, cloudy, fog, drizzle, rain, snow, thunder; незнакомые → other).",
        "**Полнота года:** флаг year_complete; неполные годы не участвуют в годовых средних.",
    ], style="List Number")
    qt = d["quality"].reset_index()
    qt.columns = ["метрика", "до", "после", "примечание"]
    R.table(qt, "Качество данных до и после очистки и журнал шагов", "notebook 02_clean.ipynb → data/processed/quality.csv", 9,
            [5.0, 3.0, 3.0, 5.0])
    dirty = d["dirty"].copy()
    if "rule" in dirty:
        dirty = dirty.groupby("rule").head(2)
        cols = [c for c in ["date", "t_min", "t_mean", "t_max", "rule", "action"] if c in dirty]
        dirty = dirty[cols]
        if "date" in dirty:
            dirty["date"] = dirty["date"].astype(str).str[:10]
    R.table(dirty.head(8), "Примеры «грязных» строк и принятые решения", "notebook 02_clean.ipynb → data/processed/dirty_examples.csv", 9)
    R.p(f"Итог: из {q.loc['rows', 'before']} строк удалено {q.loc['rows_dropped_no_temp', 'after']} (нет температуры), "
        f"t_mean восстановлена в {q.loc['missing_t_mean_before', 'after']} строках, "
        f"{q.loc['t_outliers_iqr_flagged', 'after']} дней помечены как выбросы, но оставлены. Существенная часть данных не удалялась: "
        f"реанализ — модельный продукт, грубых ошибок ввода в нём нет, поэтому очистка сводится к проверкам и флагам.")

    # ---------------- Глава 4 ----------------
    R.h("4. Трансформация и признаки", new_page=True)
    R.h("4.1. Новые признаки и обоснование порогов", 2)
    feats = [
        ("season, season_year", "DJF/MAM/JJA/SON; декабрь → зима следующего года", "сезонные тренды"),
        ("decade, era", "year // 10 · 10; pd.cut: 1940–1960 / 1961–1990 / 1991–2025", "сравнение периодов"),
        ("doy_sin, doy_cos", "sin/cos(2π · день года / 365)", "циклическое кодирование сезона"),
        ("dtr", "t_max − t_min", "суточная амплитуда"),
        ("summer_day", f"t_max > {SUMMER_TMAX:.0f} °C (индекс ETCCDI SU)", "международный индекс"),
        ("hot_day / very_hot_day", f"t_max ≥ {HOT_TMAX:.0f} °C / ≥ {VERY_HOT_TMAX:.0f} °C", "жара и экстремальная жара"),
        ("frost_day", "t_min < 0 °C (индекс ETCCDI FD)", "заморозки"),
        ("heating_day", f"t_mean ≤ {HEATING_TMEAN:.0f} °C (СП РК 2.04-01-2017)", "отопительный период"),
        ("hdd / cdd", f"Eurostat: {HDD_REF:.0f} − Tm при Tm ≤ {HDD_THRESHOLD:.0f}; Tm − {CDD_REF:.0f} при Tm ≥ {CDD_THRESHOLD:.0f}", "спрос на отопление / охлаждение"),
        ("t_norm, t_anom", f"норма дня года по {BASE_START}–{BASE_END}, сглаживание 31 день; t_mean − t_norm", "аномалия"),
        ("warm_day", "t_anom выше 2/3-квантиля аномалий базового периода", "метка классификации"),
        ("weather_group", "WMO-код → группа", "категориальный признак"),
    ]
    R.table(pd.DataFrame(feats, columns=["признак", "формула", "зачем"]), "Новые признаки",
            "src/features.py, notebook 03_transform_eda.ipynb", 9, [3.6, 8.2, 4.2])
    R.p("Обоснование порогов. Дни с заморозком (t_min < 0 °C) и летние дни (t_max > 25 °C) — стандартные индексы экспертной "
        "группы ETCCDI, что делает результаты сопоставимыми с международными исследованиями. Порог отопительного дня 8 °C "
        "взят из строительной климатологии (СП РК 2.04-01-2017, аналогично СП 131.13330): отопительный период — дни со "
        "среднесуточной температурой не выше 8 °C. Градусо-сутки рассчитаны по методике Eurostat. Порог 30 °C — порог проекта "
        "для заметного теплового стресса, 35 °C — для экстремальной жары; пороги выбраны до анализа и не подбирались по результатам.")
    R.p(f"Базовый период {BASE_START}–{BASE_END} — это **WMO Reference Period**, который ВМО сохраняет для долгосрочной оценки "
        "изменения климата. Он не совпадает с действующей стандартной климатической нормой (сейчас это 1991–2020), поэтому в отчёте "
        "он называется «базовым периодом», а не «нормой».")
    R.h("4.2. Агрегации, join и сводная таблица", 2)
    R.p("Годовые, сезонные и месячные агрегаты построены через groupby (среднее температуры, суммы осадков и снега, число "
        "дней по порогам). Норма дня года (365 строк) присоединена к дневной таблице через merge(how='left', "
        "validate='many_to_one'); проверка assert подтверждает, что число строк после join не изменилось. Норма считается "
        "только по базовому периоду, поэтому информация из будущего в признаки не попадает.")
    piv = d["pivot"].copy()
    piv.index = [f"{int(i)}s" for i in piv.index]
    piv = piv.reset_index().rename(columns={"index": "десятилетие"})
    R.table(piv.round(2), f"Сводная таблица: аномалия сезона по десятилетиям, °C к {BASE_START}–{BASE_END}",
            "notebook 03_transform_eda.ipynb → pivot_decade_season.csv", 7.4)
    pv = d["pivot"]
    delta = (pv.iloc[-1] - pv.iloc[0]).sort_values(ascending=False)
    warm_first = [str(c) for c in pv.columns if pv.iloc[0][c] > 0]
    last_pos = int((pv.iloc[-1] > 0).sum())
    R.p(f"Интерпретация: в {int(pv.index[-1])}-х теплее базового периода {last_pos} из {pv.shape[1]} сезонов. "
        + (f"Начало ряда не было однородно холодным: в {int(pv.index[0])}-х выше базового периода были сезоны "
           f"{', '.join('«' + w + '»' for w in warm_first)}, поэтому сравнение «первое десятилетие против последнего» "
           f"чувствительно к выбору точки отсчёта — надёжнее тренды и 30-летние периоды (глава 6). " if warm_first else "")
        + f"Между {int(pv.index[0])}-ми и {int(pv.index[-1])}-ми сильнее всего изменился сезон «{delta.index[0]}» "
        f"({num(delta.iloc[0], sign=True)} °C), слабее — «{delta.index[-1]}» ({num(delta.iloc[-1], sign=True)} °C). "
        f"Последнее десятилетие неполное (с 2020 года), поэтому его значения менее устойчивы.")
    R.h("4.3. Кодирование категорий и векторизация", 2)
    R.p("weather_group, season и month кодируются One-Hot (порядка нет) внутри Pipeline через OneHotEncoder; temp_band — "
        "порядковый код (cat.codes), потому что интервалы температуры упорядочены. Target encoding по warm_day запрещён: "
        "среднее целевой по категории, посчитанное на всех данных, «подсматривает» в ответ. Все признаки рассчитываются "
        "векторно (np.where, clip, pd.cut, groupby.transform), без циклов по строкам.")

    # ---------------- Глава 5 ----------------
    R.h("5. Разведочный анализ и визуализация", new_page=True)
    R.h("5.1. Описательные статистики", 2)
    da = d["desc"].loc["annual"].copy() if "annual" in d["desc"].index.get_level_values(0) else None
    if da is not None:
        da = da[[c for c in ["mean", "50%", "std", "min", "max", "skew"] if c in da]].round(2).reset_index()
        da.columns = ["показатель (за год)"] + list(da.columns[1:])
        R.table(da, "Описательные статистики годовых показателей", "notebook 03_transform_eda.ipynb → descriptive_stats.csv", 9)
    R.p(f"Среднегодовая температура в ячейке ERA5 — {num(annual.t_mean.mean())} °C (медиана {num(annual.t_mean.median())}, "
        f"стандартное отклонение {num(annual.t_mean.std())} °C). Число жарких дней сильно меняется от года к году "
        f"(от {int(annual.hot_days.min())} до {int(annual.hot_days.max())}), поэтому важно сравнивать не отдельные годы, а периоды и тренды. "
        f"Абсолютные значения реанализа могут отличаться от метеостанции «Алматы» из-за сглаженного рельефа ячейки, но изменения во времени сопоставимы.")
    R.h("5.2. Графики и их интерпретация", 2)
    R.figure("01_distribution_by_era.png", "Распределение среднесуточной температуры по эпохам (KDE и ECDF)",
             "notebook 03_transform_eda.ipynb, рис. 1 (seaborn)", 13.1)
    em = d["era_means"]
    R.p(f"Распределение дневной температуры бимодально — отдельные «горбы» зимы и лета, поэтому среднее и медиана дневных "
        f"значений мало говорят о «типичном дне». Средняя по эпохам: " + "; ".join(f"{e} — {num(v)} °C" for e, v in em.items())
        + ". Если кривая ECDF последней эпохи лежит правее остальных по всей длине, значит сдвинулось всё распределение, "
        "а не только отдельные экстремумы.")
    R.figure("02_annual_trend.png", "Среднегодовая температура, линейный тренд и 10-летнее скользящее среднее",
             "notebook 03_transform_eda.ipynb, рис. 2 (matplotlib)", 13.1)
    resid_sd = float(np.std(annual.t_mean - np.polyval(np.polyfit(annual.year, annual.t_mean, 1), annual.year), ddof=1))
    R.p(f"Линейный тренд — {num(trend.statistic, sign=True)} °C за 10 лет. 10-летнее скользящее среднее показывает, насколько "
        f"рост равномерен: участки, где оно идёт горизонтально, — периоды временной стагнации на фоне тренда. Типичное отклонение "
        f"отдельного года от линии тренда — {num(resid_sd)} °C, что сопоставимо с изменением по тренду за "
        f"{num(resid_sd / max(float(trend.statistic), 1e-9) * 10, 0)} лет; поэтому выводы делаются по тренду и 30-летним "
        f"периодам, а не по отдельным годам.")
    R.figure("03_warming_stripes.png", f"«Полоски потепления»: аномалия года относительно {BASE_START}–{BASE_END}",
             "notebook 03_transform_eda.ipynb, рис. 3 (matplotlib)", 13.1)
    R.p(f"Из 10 самых тёплых лет (по аномалии) {n_recent_in_top} приходятся на {RECENT_START}–{RECENT_END} гг.: "
        f"{', '.join(map(str, warm_years))}. Отдельные тёплые годы встречаются и в начале ряда, но частота красных полос "
        f"заметно растёт к концу периода.")
    R.figure("04_pivot_decade_season.png", "Аномалия сезона по десятилетиям (сводная таблица как тепловая карта)",
             "notebook 03_transform_eda.ipynb, рис. 4 (seaborn)", 9.0)
    n_up = int((pv.iloc[-1] > pv.iloc[0]).sum())
    R.p(f"Тепловая карта показывает ту же сводную таблицу, что и таблица в главе 4. Последнее десятилетие теплее первого "
        f"в {n_up} из {pv.shape[1]} сезонов" + (", то есть потепление не ограничено одним временем года." if n_up == pv.shape[1] else "."))
    R.figure("05_box_by_decade.png", "Среднегодовая температура по десятилетиям (boxplot)",
             "notebook 03_transform_eda.ipynb, рис. 5 (seaborn)", 13.1)
    dec = annual.groupby("decade")["t_mean"].agg(["median", "std"])
    step = float(dec["median"].diff().abs().mean())
    R.p(f"Медиана десятилетия: {int(dec.index[0])}-е — {num(dec['median'].iloc[0])} °C, {int(dec.index[-1])}-е — "
        f"{num(dec['median'].iloc[-1])} °C; самое холодное десятилетие по медиане — {int(dec['median'].idxmin())}-е. "
        f"Разброс лет внутри десятилетия в среднем {num(dec['std'].mean())} °C, а медианы соседних десятилетий отличаются "
        f"в среднем на {num(step)} °C"
        + (" — меньше внутреннего разброса, поэтому для проверки используются 30-летние периоды и тренд за весь ряд."
           if step < dec["std"].mean() else "."))
    R.figure("06_extremes_per_year.png", "Жаркие (≥ 30 °C) и очень жаркие (≥ 35 °C) дни, заморозки и отопительные дни по годам",
             "notebook 03_transform_eda.ipynb, рис. 6 (matplotlib)", 13.1)
    R.p(f"Жарких дней в среднем {k['hot_days_base']} в год в {BASE_START}–{BASE_END} и {k['hot_days_recent']} в "
        f"{RECENT_START}–{RECENT_END}; очень жарких — {k['very_hot_days_base']} → {k['very_hot_days_recent']}. Дней с "
        f"заморозком стало меньше ({k['frost_days_base']} → {k['frost_days_recent']}), отопительный период короче "
        f"({k['heating_days_base']} → {k['heating_days_recent']} дней). Какие из этих изменений статистически значимы с учётом "
        f"межгодовой изменчивости, проверяется в разделе 6.4.")
    R.figure("07_winter_snow.png", "Зима и снег: связь температуры зимы и снегопадов, снег по зимам",
             "notebook 03_transform_eda.ipynb, рис. 7 (seaborn + matplotlib)", 13.1)
    R.p(f"Связь температуры зимы и количества снега проверена формально (раздел 6.8). Итог: {ins.loc['winter_snow', 'conclusion_ru']}")
    R.figure("08_monthly_climatology.png", f"Средняя температура по месяцам: {BASE_START}–{BASE_END} против {RECENT_START}–{RECENT_END}",
             "notebook 03_transform_eda.ipynb, рис. 8 (seaborn)", 12.3)
    mdiff = d["month_diff"]
    R.p(f"Средняя температура {int((mdiff > 0).sum())} из 12 месяцев в {RECENT_START}–{RECENT_END} выше, чем в базовом периоде; "
        f"сильнее всего потеплел месяц № {int(mdiff.idxmax())} ({num(mdiff.max(), sign=True)} °C), слабее — № {int(mdiff.idxmin())} "
        f"({num(mdiff.min(), sign=True)} °C). Полосы 95% ДИ показывают, где различие устойчиво.")
    R.figure("09_correlation_matrix.png", "Корреляционная матрица годовых показателей (Pearson)",
             "notebook 03_transform_eda.ipynb, рис. 9 (seaborn)", 10.7)
    R.p(f"Корреляция года со среднегодовой температурой r = {num(annual[['year', 't_mean']].corr().iloc[0, 1])}. "
        "**Корреляция ≠ причинность:** год ничего не "
        "«вызывает» — за ним стоят парниковые газы, рост города и другие факторы, которых в данных нет. Индексы жары, "
        "заморозков и градусо-сутки почти функционально связаны со средней температурой, поэтому их нельзя одновременно "
        "использовать как независимые признаки в одной регрессии (мультиколлинеарность).")
    R.h("5.3. Сравнение библиотек визуализации", 2)
    R.figure("10_matplotlib_vs_seaborn.png", "Один и тот же график в matplotlib (черновик) и seaborn (для заказчика)",
             "notebook 03_transform_eda.ipynb, рис. 10", 12.3)
    R.p("matplotlib даёт полный контроль над каждым элементом и удобен для нестандартных графиков — «полосок потепления», "
        "нескольких панелей с разными осями (рис. 3, 6). Но линию регрессии, доверительную полосу и легенду приходится собирать "
        "вручную. seaborn строит то же одной функцией regplot с 95% ДИ, работает напрямую с DataFrame и сразу даёт аккуратный стиль; "
        "он удобнее для статистических графиков (KDE, ECDF, boxplot, heatmap), но менее гибок для нестандартной вёрстки. "
        "В проекте: matplotlib — для диагностики и нестандартных графиков, seaborn — для графиков «для заказчика».")
    R.h("5.4. Гипотезы, которые пошли в главу 6", 2)
    R.bullets([
        f"Последние 30 лет теплее базового периода {BASE_START}–{BASE_END}.",
        "Число жарких дней выросло, а заморозков и отопительных дней — уменьшилось.",
        "В годовом ряду есть монотонный тренд, а не случайные колебания.",
        "Потепление ускорилось после 1980 года; сезоны теплеют с разной скоростью.",
        "Тёплые зимы менее снежные.",
    ], style="List Number")

    # ---------------- Глава 6 ----------------
    R.h("6. Статистический вывод и проверка гипотез", new_page=True)
    R.h("6.1. Зависимость наблюдений и выбор методов", 2)
    R.p(f"Классические тесты предполагают независимость наблюдений. В климатических рядах это не так: автокорреляция "
        f"дневных аномалий температуры с лагом 1 день равна {num(dep['daily_anom_lag1'])}, то есть соседние дни почти "
        f"повторяют друг друга. Для годового ряда без тренда автокорреляция остатков — {num(dep['annual_resid_lag1'])}, "
        f"эффективный размер выборки ≈ {num(dep['annual_n_eff'], 0)} вместо {int(float(dep['annual_n']))} лет, статистика "
        f"Дарбина–Уотсона {num(dep['durbin_watson_annual'])}. При положительной автокорреляции стандартные ошибки занижены, "
        f"а p-value получаются **слишком оптимистичными** (риск ошибки I рода выше заявленных 5%).")
    R.p("Поэтому: (1) дни не тестируются как независимые наблюдения — используются годовые значения; (2) для сравнения "
        "периодов применяется t-тест с эффективным n и block bootstrap (блоки по 5 лет сохраняют «память» ряда); (3) ДИ тренда "
        "рассчитан с ошибками Ньюи–Уэста (HAC) и block bootstrap; (4) тренд проверяется модифицированным тестом Манна–Кендалла "
        "(Hamed & Rao, 1998). Классические результаты приводятся рядом, чтобы было видно, как меняется вывод. Уровень значимости α = 0.05; "
        "при p < α нулевая гипотеза отвергается, при p ≥ α — данных недостаточно, чтобы её отвергнуть.")
    R.h("6.2. Доверительные интервалы: средняя температура и скорость потепления", 2)
    widths = [float(x) for x in re.findall(r"(-?\d+\.\d+)", str(ins.loc['mean_recent_ci', 'extra']))]
    w_block = float(ins.loc['mean_recent_ci', 'ci_high']) - float(ins.loc['mean_recent_ci', 'ci_low'])
    w_t = widths[1] - widths[0] if len(widths) >= 2 else np.nan
    R.p(f"{ins.loc['mean_recent_ci', 'conclusion_ru']} Для сравнения: {ins.loc['mean_recent_ci', 'extra']}. "
        + ("Интервалы, не учитывающие зависимость лет, уже — они переоценивают точность."
           if w_t < w_block else
           "Здесь интервалы почти совпадают: внутри 30-летнего периода автокорреляция лет слабая, поэтому поправка мало что меняет."))
    R.p(f"Скорость потепления: {num(trend.statistic)} °C за 10 лет; 95% ДИ по block bootstrap {num(trend.ci_low)}…{num(trend.ci_high)} "
        f"({trend.extra}). " + ("Ни один интервал не включает ноль, значит вывод о потеплении устойчив к выбору метода. "
        if float(trend.ci_low) > 0 else "Нижняя граница интервала не выше нуля — вывод о потеплении неустойчив. ") +
        f"R² линейного тренда — {num(trend.effect)}: год объясняет эту долю межгодовой изменчивости, остальное — естественные колебания.")
    R.figure("11_bootstrap.png", "Bootstrap-распределения: среднее 1996–2025 и наклон тренда (block bootstrap)",
             "notebook 04_inference_tests.ipynb, рис. 11", 12.3)

    def test_block(title, everyday, h0, h1, why, item, extra_text=""):
        r = ins.loc[item]
        R.h(title, 2)
        R.bullets([
            f"**Житейская гипотеза:** {everyday}",
            f"**H0:** {h0} **H1:** {h1}",
            f"**Почему этот тест:** {why}",
            "**α = 0.05:** при p < 0.05 отвергаем H0; при p ≥ 0.05 — данных недостаточно, чтобы утверждать различие.",
            f"**Результат:** статистика = {num(r.statistic)}, p {fmt_p(float(r.p_value))}"
            + (f", {r.effect_name} = {num(r.effect)}" if isinstance(r.effect_name, str) else "")
            + (f"; 95% ДИ {num(r.ci_low)}…{num(r.ci_high)}" if not pd.isna(r.ci_low) else "")
            + (f"; {r.extra}" if isinstance(r.extra, str) else "") + ".",
            f"**Вывод для заказчика:** {r.conclusion_ru}",
        ])
        if extra_text:
            R.p(extra_text)

    test_block(f"6.3. Тест 1: теплее ли последние 30 лет, чем {BASE_START}–{BASE_END}?",
               "в последние десятилетия в Алматы стало теплее, чем в середине XX века.",
               "средняя годовая температура в двух периодах одинакова.", "средние различаются (двусторонняя).",
               "две непересекающиеся группы по 30 лет, числовая шкала, дисперсии могут различаться → Welch t-test; из-за "
               "автокорреляции SE считается по эффективному n, ДИ — block bootstrap; Mann–Whitney — непараметрическая проверка "
               "(нормальность проверялась тестом Шапиро–Уилка).", "test_periods",
               "Размер эффекта Cohen's d показывает, насколько велика разница относительно разброса лет; кроме d приводится "
               "разница в градусах — она понятнее заказчику.")
    R.h("6.4. Тест 2: изменилась ли частота жарких дней, заморозков и отопительных дней?", 2)
    R.p("**Почему не χ² по дням.** Сравнение ~22 000 дней по таблице сопряжённости формально даёт огромную выборку, но "
        "соседние дни зависимы, поэтому p получается заниженным. Корректнее сгруппировать по годам: одно наблюдение = "
        "число таких дней в году. Сравниваются 30 и 30 годовых значений тем же набором методов (Welch с эффективным n, "
        "Mann–Whitney, block bootstrap ДИ). H0: среднее число таких дней в году одинаково в двух периодах; H1: различается. "
        "Так как показателей семь, используется поправка Бонферрони: α = 0.05/7 ≈ 0.007.")
    pt = d["pcmp"][["label", "mean_1961_1990", "mean_1996_2025", "diff", "ci_low", "ci_high", "p_welch_eff", "p_mannwhitney", "significant_bonf"]].copy()
    pt["95% ДИ"] = pt.apply(lambda r: f"{num(r.ci_low, 1)}…{num(r.ci_high, 1)}", axis=1)
    pt["p (n_eff)"] = pt["p_welch_eff"].map(lambda v: fmt_p(v))
    pt["p (MW)"] = pt["p_mannwhitney"].map(lambda v: fmt_p(v))
    pt["знач. (Бонф.)"] = pt["significant_bonf"].map({True: "да", False: "нет"})
    pt = pt[["label", "mean_1961_1990", "mean_1996_2025", "diff", "95% ДИ", "p (n_eff)", "p (MW)", "знач. (Бонф.)"]].round(1)
    pt.columns = ["показатель (в год)", "1961–1990", "1996–2025", "разница", "95% ДИ", "p (n_eff)", "p (MW)", "знач."]
    R.table(pt, "Сравнение годовых счётчиков между периодами", "notebook 04_inference_tests.ipynb → period_comparison.csv", 8)
    for item in ["test_hot_days", "test_frost_days", "test_heating_days"]:
        R.p("• " + ins.loc[item, "conclusion_ru"])
    chi_txt = str(ins.loc['test_day_types', 'conclusion_ru']).split("): ", 1)[-1]
    R.p(f"Для иллюстрации рассчитан и χ² по дням (тип дня × период; p занижен из-за зависимости дней): {chi_txt} "
        f"Это хороший пример того, что **статистически значимый эффект может быть практически малым**: Cramér's V мал, "
        f"хотя p очень маленький из-за огромного числа дней; к тому же этот p занижен из-за зависимости дней.")
    test_block("6.5. Тест 3: есть ли монотонный тренд? (Mann–Kendall)",
               "температура растёт систематически, а не колеблется случайно.",
               "в годовом ряду нет монотонного тренда.", "тренд есть.",
               "непараметрический тест — стандарт для климатических рядов: не требует нормальности и линейности, устойчив к "
               "выбросам. Модификация Hamed–Rao увеличивает дисперсию статистики при значимой автокорреляции рангов; наклон Сена — "
               "устойчивая оценка скорости.", "test_mann_kendall")
    mkt = d["mk"][["variable", "unit", "tau", "p_classic", "p_modified", "variance_factor", "sen_per_decade"]].copy()
    mkt["p_classic"] = mkt["p_classic"].map(fmt_p)
    mkt["p_modified"] = mkt["p_modified"].map(fmt_p)
    mkt = mkt.round(3)
    mkt.columns = ["показатель", "ед.", "tau", "p (классич.)", "p (Hamed–Rao)", "поправка дисперсии", "Сен за 10 лет"]
    R.table(mkt, "Тест Манна–Кендалла: классический и модифицированный", "notebook 04_inference_tests.ipynb → mann_kendall.csv", 8)
    test_block("6.6. Тест 4: ускорилось ли потепление после 1980 года?",
               "в последние десятилетия теплеет быстрее, чем раньше.",
               "наклон тренда до и после 1980 одинаков (коэффициент излома β2 = 0).", "β2 ≠ 0.",
               "кусочно-линейная регрессия t = β0 + β1·(год − 1940) + β2·max(0, год − 1980); β2 — изменение наклона. "
               "SE — HAC (Ньюи–Уэст); классический F-тест — для сравнения. Точка 1980 зафиксирована заранее, а не подобрана "
               "по данным (подбор завысил бы значимость). Сравнение «пересекаются ли ДИ двух наклонов» — только грубая прикидка.",
               "acceleration")
    R.h("6.7. Скорость потепления по сезонам", 2)
    stt = st.reset_index()[["season", "n_years", "slope_decade", "ci_low", "ci_high", "p_value", "mk_mod_p"]].copy()
    stt["p_value"] = stt["p_value"].map(fmt_p)
    stt["mk_mod_p"] = stt["mk_mod_p"].map(fmt_p)
    stt = stt.round(3)
    stt.columns = ["сезон / период", "лет", "°C за 10 лет", "ДИ низ", "ДИ верх", "p (HAC)", "p (MK mod)"]
    R.table(stt, "Тренды по сезонам (95% ДИ с HAC-ошибками)", "notebook 04_inference_tests.ipynb → seasonal_trends.csv", 9)
    R.figure("12_seasonal_trends.png", "Скорость потепления по сезонам с 95% ДИ", "notebook 04_inference_tests.ipynb, рис. 12", 9.8)
    R.p(f"{ins.loc['seasons', 'conclusion_ru']} Сравниваются четыре сезона, поэтому для значимости тренда каждого сезона "
        f"используется поправка Бонферрони (α/4 = 0.0125). Ряды по сезонам короче и шумнее годового, поэтому риск ошибки II рода выше.")
    test_block("6.8. Тест 5: зима и снег",
               "потепление зим сокращает снегопады.",
               "нет монотонного тренда снега за зиму; нет связи температуры зимы и количества снега.",
               "тренд/связь есть.",
               "модифицированный Mann–Kendall для снега (ряд скошен, есть нулевые и экстремальные зимы); ранговая корреляция "
               "Спирмена — связь может быть нелинейной.", "winter_snow")
    R.h("6.9. Что p-value не означает", 2)
    R.bullets([
        "p = 0.03 — не «вероятность того, что H0 верна». Это вероятность получить такой же или более сильный результат, "
        "если H0 верна и выполнены предпосылки теста.",
        "Маленький p не означает большой эффект: решение принимается по размеру эффекта в °C, днях и процентах.",
        "p ≥ 0.05 не доказывает отсутствие эффекта — только то, что данных недостаточно, чтобы его увидеть (риск ошибки II рода).",
        "p зависит от предпосылок: при автокорреляции классический p занижен, поэтому в отчёте используются скорректированные методы.",
    ])

    # ---------------- Глава 7 ----------------
    R.h("7. Модели: регрессия и классификация", new_page=True)
    R.p(f"Цель числовая (температура), поэтому регрессия — основная задача, классификация — дополнительная. Данные "
        f"разбиты **по времени**: обучение {y0}–{int(float(diag['train_end']))}, проверка {int(float(diag['train_end'])) + 1}–{y1}. "
        "Случайный split перемешал бы соседние дни и месяцы между train и test, и модель косвенно «увидела» бы ответ. "
        "Временной split соответствует реальному использованию: учимся на прошлом, проверяем на новом.")
    R.h("7.1. Регрессия как теория: линейный тренд годовой температуры", 2)
    c = d["coefs"]
    a1 = c.loc[c.model == "A1_linear_trend", ["term", "coef", "se", "p_value", "ci_low", "ci_high"]].copy()
    a2 = c.loc[c.model == "A2_hinge_1980", ["term", "coef", "se", "p_value", "ci_low", "ci_high"]].copy()
    ab = pd.concat([a1.assign(model="A1: линейная"), a2.assign(model="A2: с изломом 1980")])
    ab["p_value"] = ab["p_value"].map(fmt_p)
    ab = ab[["model", "term", "coef", "se", "p_value", "ci_low", "ci_high"]].round(4)
    R.table(ab, "Коэффициенты моделей годовой температуры (OLS)", "notebook 05_models.ipynb → regression_coefs.csv", 9)
    R.p(f"R² линейной модели — {num(diag['A1_r2'], 3)}, модели с изломом — {num(diag['A2_r2'], 3)} (скорректированный R² "
        f"{num(diag['A1_adj_r2'], 3)} → {num(diag['A2_adj_r2'], 3)}); F-тест на излом: F = {num(diag['A_F_hinge'])}, "
        f"p {fmt_p(float(diag['A_F_hinge_p']))}. Диагностика остатков линейной модели: Durbin–Watson {num(diag['A_durbin_watson'])}, "
        f"автокорреляция остатков с лагом 1 год {num(diag['A_resid_lag1'])}, тест Шапиро–Уилка p {fmt_p(float(diag['A_shapiro_p']))}"
        + (" (небольшое отклонение от нормальности — поэтому выводы опираются и на bootstrap/непараметрические методы)."
           if float(diag['A_shapiro_p']) < 0.05 else " (остатки близки к нормальным).")
        + (f" Модель с изломом заметно лучше (F-тест p {fmt_p(float(diag['A_F_hinge_p']))}): одна прямая на весь период "
           f"плохо описывает ряд, рост сосредоточен после 1980 года." if float(diag['A_F_hinge_p']) < 0.05 else
           " Излом не улучшает модель значимо: одна прямая описывает ряд не хуже."))
    R.figure("13_regression_diagnostics.png", "Диагностика регрессии: остатки, Q-Q график, автокорреляция остатков",
             "notebook 05_models.ipynb, рис. 13", 12.3)
    R.h("7.2. Регрессия «для заказчика»: месячная температура против нормы месяца", 2)
    R.p("Модель: t_mean месяца ~ год + месяц (One-Hot) + осадки + снег + радиация + ветер + часы осадков. Препроцессинг "
        "(SimpleImputer, StandardScaler, OneHotEncoder) находится внутри Pipeline и обучается только на train. Baseline — "
        "«климатическая норма месяца»: среднее этого месяца за годы обучения. Сравниваются линейная регрессия, Ridge с подбором "
        "alpha (GridSearchCV на TimeSeriesSplit) и градиентный бустинг на деревьях. Главная метрика — RMSE (в °C, сильнее "
        "штрафует большие промахи); также MAE и R².")
    rt = reg.round(3)
    rt.columns = ["модель", "RMSE, °C", "MAE, °C", "R²", "средняя ошибка (смещение), °C"]
    R.table(rt, f"Регрессия: качество на test {int(float(diag['train_end'])) + 1}–{y1}", "notebook 05_models.ipynb → regression_metrics.csv", 9)
    R.p(f"Лучшая модель ({best_reg.model}) снижает RMSE с {num(base_reg.rmse)} до {num(best_reg.rmse)} °C. Ключевая деталь — "
        f"смещение: «норма прошлого» систематически занижает температуру новых лет (средняя ошибка {num(base_reg.bias_mean_error, sign=True)} °C), "
        f"потому что не знает о потеплении. Коэффициент года при фиксированных месяце, осадках, радиации и ветре — "
        f"{num(diag['B_year_per_decade'], sign=True)} °C за 10 лет (95% HAC ДИ {num(diag['B_year_ci_low'])}…{num(diag['B_year_ci_high'])})"
        + (": тренд сохраняется после учёта сезона и облачности. " if float(diag['B_year_ci_low']) > 0 else
           ": на обучающем периоде 1940–" + str(int(float(diag['train_end']))) + " он статистически не отличим от нуля. "
           "Это согласуется с тестом ускорения: до 1980 года температура почти не росла, и линейный эффект года, "
           "усреднённый по всему обучающему периоду, получается слабым. Поэтому модель и на test всё ещё недооценивает "
           "температуру, хотя смещение меньше, чем у «нормы месяца». ")
        + ("Градиентный бустинг уступает линейной модели: деревья не экстраполируют год за пределы обучения. "
           if reg.set_index("model").loc["hist_gradient_boosting", "rmse"] > best_reg.rmse else
           "Градиентный бустинг сопоставим с линейной моделью, но деревья не экстраполируют год за пределы обучения, "
           "поэтому для продления тренда линейная модель надёжнее. ")
        + f"Максимальный VIF числовых признаков — {num(diag['B_max_vif'])}"
        + (": сильной мультиколлинеарности нет." if float(diag['B_max_vif']) < 5 else
           ": умеренная мультиколлинеарность (осадки и часы осадков связаны); на прогноз это почти не влияет, "
           "но отдельные коэффициенты этих признаков интерпретировать не стоит."))
    R.figure("14_regression_test_residuals.png", "Остатки на test: линейная модель против нормы месяца",
             "notebook 05_models.ipynb, рис. 14", 12.3)
    R.p("**Ограничение:** осадки, радиация и ветер известны только по факту месяца. Это объясняющая модель («nowcast»), "
        "а не прогноз будущей температуры.")
    R.h("7.3. Классификация: аномально тёплый день", 2)
    R.p(f"Метка warm_day = 1, если аномалия дня выше 2/3-квантиля аномалий базового периода; в стабильном климате таких "
        f"дней около трети. Доля тёплых дней в train — {num(float(diag['C_warm_threshold_share_train']) * 100, 1)}%, "
        f"в test — {num(float(diag['C_warm_share_test']) * 100, 1)}%: уже сам сдвиг доли — признак потепления.")
    R.p("**Важно: это не прогноз погоды.** Признаки — характеристики того же дня (осадки, снег, ветер, радиация, тип погоды), "
        "известные только по факту. Модель отвечает на вопрос «можно ли по уже наблюдённой погоде дня и его дате отличить "
        "аномально тёплый день», а не «будет ли завтра тепло».")
    leak = pd.DataFrame([
        ("t_max, t_min, t_mean, t_apparent", "сама температура или её прямая функция"),
        ("t_anom, t_norm, temp_band, dtr", "считаются из целевой температуры"),
        ("hdd, cdd, hot_day, frost_day, heating_day, day_type", "пороги по температуре"),
        ("et0_mm", "Open-Meteo считает эвапотранспирацию FAO с использованием температуры"),
        ("warm_day", "это метка"),
    ], columns=["нельзя класть в X", "почему (утечка)"])
    R.table(leak, "Запрет утечки целевой переменной", "notebook 05_models.ipynb (проверяется assert)", 9, [7.0, 9.0])
    ct = cls[["model", "accuracy", "precision", "recall", "f1", "roc_auc", "predicted_share", "actual_share"]].round(3)
    ct.columns = ["модель", "accuracy", "precision", "recall", "F1", "ROC-AUC", "доля «тёплых» в прогнозе", "доля факт"]
    R.table(ct, "Классификация: качество на test", "notebook 05_models.ipynb → classification_metrics.csv", 8)
    cmx = d["cm"]
    R.p(f"Baseline «самый частый класс» имеет F1 = {num(cls.iloc[0].f1, 3)}, «стационарный климат» (случайно 1/3 дней) — "
        f"{num(cls.iloc[1].f1, 3)}. Лучшая модель ({best_cls.model}) — F1 = {num(best_cls.f1, 3)}, ROC-AUC = {num(best_cls.roc_auc, 3)}, "
        f"precision = {num(best_cls.precision, 3)}, recall = {num(best_cls.recall, 3)}. Гиперпараметры подобраны GridSearchCV на "
        f"TimeSeriesSplit по F1: логистическая регрессия C = {diag['C_logit_C']}, бустинг {diag['C_hgb_params']}. "
        f"Матрица ошибок лучшей модели: верно найдено {int(cmx.iloc[1, 1])} тёплых дней, пропущено {int(cmx.iloc[1, 0])}, "
        f"ложных срабатываний {int(cmx.iloc[0, 1])}.")
    auc = float(best_cls.roc_auc)
    auc_txt = ("ROC-AUC близок к 0.5–0.7: признаки различают тёплые дни лишь умеренно, основной сигнал — в годе (тренде), а не в погоде дня."
               if auc < 0.7 else "ROC-AUC ≥ 0.7: признаки дня заметно помогают отличить аномально тёплый день.")
    R.p("Accuracy здесь обманчива: классы несбалансированы, а доля тёплых дней в test отличается от train. Если модель "
        "почти всегда отвечает «тёплый» (сравните долю «тёплых» в прогнозе с фактом), высокий recall достаётся «дёшево», "
        "поэтому решение принимается по F1, precision и ROC-AUC вместе. " + auc_txt)
    R.figure("15_classification.png", "Матрица ошибок, ROC-кривые и доля тёплых дней по годам test",
             "notebook 05_models.ipynb, рис. 15", 13.1)
    R.h("7.4. Вывод по моделям", 2)
    R.p(f"Регрессионная модель лучше «нормы месяца» на новых годах ({num(base_reg.rmse)} → {num(best_reg.rmse)} °C RMSE). "
        f"Для практики это значит: использовать в планах «норму» прошлого без поправки на тренд "
        f"нельзя — она систематически занижает температуру. Классификатор лучше baseline по F1, но как инструмент прогноза "
        f"не применим (нет данных из будущего); его роль — показать, что вероятность аномально тёплого дня растёт со временем.")

    # ---------------- Глава 8 ----------------
    R.h("8. Результаты, ограничения и воспроизводимость", new_page=True)
    R.h("8.1. Ответы на вопросы главы 1", 2)
    R.bullets([
        f"**Скорость потепления:** {num(trend.statistic)} °C за 10 лет (95% ДИ {num(trend.ci_low)}…{num(trend.ci_high)}), "
        f"около {num(k['warming_total'])} °C за {y1 - y0} лет; тренд подтверждён модифицированным тестом Манна–Кендалла "
        f"(p {fmt_p(float(ins.loc['test_mann_kendall', 'p_value']))}).",
        f"**Последние 30 лет против {BASE_START}–{BASE_END}:** {ins.loc['test_periods', 'conclusion_ru']}",
        f"**Ускорение и сезоны:** {ins.loc['acceleration', 'conclusion_ru']} {ins.loc['seasons', 'conclusion_ru']}",
        f"**Экстремумы и отопление:** жарких дней {k['hot_days_base']} → {k['hot_days_recent']}, очень жарких "
        f"{k['very_hot_days_base']} → {k['very_hot_days_recent']}, заморозков {k['frost_days_base']} → {k['frost_days_recent']}, "
        f"отопительных дней {k['heating_days_base']} → {k['heating_days_recent']} в год; градусо-сутки отопления {k['hdd_change_pct']}%. "
        + "Статистически значимо (с поправкой Бонферрони): " + (", ".join(pc.loc[pc.significant_bonf, "label"]) or "ни один показатель")
        + "; не доказано: " + (", ".join(pc.loc[~pc.significant_bonf, "label"]) or "—") + ".",
    ], style="List Number")
    R.h("8.2. Рекомендации заказчику", 2)
    R.bullets([
        f"Планировать отопительный сезон и тепловую нагрузку по свежей климатической базе (1991–2020 или последние 30 лет), "
        f"а не по {BASE_START}–{BASE_END}: разница средних — {num(k['diff_periods'], sign=True)} °C.",
        (f"Учитывать рост жары: {k['hot_days_recent']} жарких дней в год вместо {k['hot_days_base']} — графики работ на улице, "
         f"озеленение и затенение, готовность здравоохранения." if bool(pc.loc["hot_days", "significant_bonf"]) else
         f"Мониторить жару: жарких дней стало {k['hot_days_base']} → {k['hot_days_recent']} в год, но с учётом межгодовой "
         f"изменчивости рост пока статистически не доказан — меры по жаре планировать, опираясь на продолжающийся рост температуры."),
        (f"Закладывать скорость потепления последних десятилетий ≈ {num(k['slope_post1980'])} °C за 10 лет (после 1980), "
         f"а не среднюю за весь ряд ({num(k['trend_per_decade'])}), в планы на 10–20 лет; дальнюю экстраполяцию заменять климатическими сценариями."
         if accel_ok else
         f"Закладывать продолжение тренда ≈ {num(k['trend_per_decade'])} °C за 10 лет в планы на 10–20 лет; дальнюю экстраполяцию "
         f"заменять климатическими сценариями."),
        "Для решений по районам города — дополнить анализ данными метеостанций и несколькими точками сетки.",
    ], style="List Number")
    R.h("8.3. Ограничения", 2)
    R.bullets([
        "**Реанализ, а не станция:** ERA5 — модельная реконструкция на сетке ~25 км; рельеф предгорий сглажен, поэтому абсолютные "
        "температуры отличаются от метеостанций; тренды надёжнее абсолютных значений.",
        "**Одна ячейка ≠ весь город:** анализ не описывает различия между центром, предгорьями и северными районами; для "
        "пространственного сравнения нужны несколько точек или вся сетка.",
        f"**Неоднородность во времени:** в 1940–1950-х в реанализ ассимилировано меньше наблюдений, неопределённость начала ряда выше. "
        f"Проверка чувствительности: тренд за {y0}–{y1} — {num(trend.statistic, sign=True)} °C/10 лет, без 1940-х (1950–{y1}) — "
        f"{num(st.loc['годовая 1950+', 'slope_decade'], sign=True)} °C/10 лет (95% ДИ {num(st.loc['годовая 1950+', 'ci_low'])}…"
        f"{num(st.loc['годовая 1950+', 'ci_high'])}). Вывод о потеплении от выбора начала ряда не зависит, но величина скорости — зависит.",
        "**Автокорреляция и нестационарность:** даже скорректированные методы опираются на предпосылки (например, длина блока "
        "5 лет); линейный тренд — упрощение.",
        "**Неучтённые переменные:** урбанизация, изменения землепользования, аэрозоли — данных о них в проекте нет, поэтому причины не анализируются.",
        "**Классификатор** не является прогнозом: признаки известны только по факту дня.",
    ])
    R.h("8.4. Что можно улучшить", 2)
    R.bullets([
        "Сравнить с наблюдениями метеостанции «Алматы» (Казгидромет) и с ERA5-Land (сетка ~9 км).",
        "Взять несколько ячеек сетки (центр, предгорья, север) и сравнить скорости потепления.",
        "Проанализировать даты перехода температуры через 0, 5 и 10 °C (длина тёплого периода, начало весны).",
        "Для прогноза — модели с лагами прошлых дней и проверкой на скользящем окне.",
    ])
    R.h("8.5. Как воспроизвести", 2)
    R.p("Порядок: python -m venv .venv → активировать окружение → pip install -r requirements.txt → "
        "python src/run_notebooks.py --all. Команда скачивает данные (если их нет), исполняет ноутбуки 01–05 в чистом "
        "пространстве имён (аналог Restart Kernel → Run All), сохраняет выводы ячеек, строит дэшборд и этот отчёт. "
        "Сырые данные в data/raw/ не изменяются (проверка: python src/download_data.py --verify); всё в data/processed/ "
        "и reports/figures/ — результат кода. Зафиксированы random.seed(42), np.random.seed(42), random_state = 42; "
        "пути строятся через pathlib от корня проекта. Версии библиотек — в requirements.txt.")
    R.h("8.6. Использование ИИ", 2)
    R.bullets(INFO.AI_USAGE)

    # ---------------- Источники ----------------
    R.h("Список источников", new_page=True)
    R.bullets([
        "Zippenfenig, P. (2023). Open-Meteo.com Weather API [Computer software]. Zenodo. https://doi.org/10.5281/zenodo.7970649",
        "Open-Meteo. Historical Weather API documentation. https://open-meteo.com/en/docs/historical-weather-api",
        "Hersbach, H. et al. (2023). ERA5 hourly data on single levels from 1940 to present [Data set]. Copernicus Climate Change "
        "Service (C3S) Climate Data Store. https://doi.org/10.24381/cds.adbb2d47",
        "Hersbach, H. et al. (2020). The ERA5 global reanalysis. Quarterly Journal of the Royal Meteorological Society, 146(730), "
        "1999–2049. https://doi.org/10.1002/qj.3803",
        "World Meteorological Organization (2017). WMO Guidelines on the Calculation of Climate Normals (WMO-No. 1203).",
        "WMO. Climatological Normals: 1961–1990 retained as reference period for long-term climate change assessment. "
        "https://community.wmo.int/",
        "ETCCDI. Definitions of the 27 core climate change indices. https://etccdi.pacificclimate.org/list_27_indices.shtml",
        "Eurostat. Cooling and heating degree days (nrg_chdd) — reference metadata. https://ec.europa.eu/eurostat/cache/metadata/en/nrg_chdd_esms.htm",
        "СП РК 2.04-01-2017. Строительная климатология. Астана, 2017.",
        "Hamed, K. H., & Rao, A. R. (1998). A modified Mann-Kendall trend test for autocorrelated data. Journal of Hydrology, 204(1–4), 182–196.",
        "Sen, P. K. (1968). Estimates of the regression coefficient based on Kendall's tau. JASA, 63(324), 1379–1389.",
        "Newey, W. K., & West, K. D. (1987). A simple, positive semi-definite, heteroskedasticity and autocorrelation consistent "
        "covariance matrix. Econometrica, 55(3), 703–708.",
        "Künsch, H. R. (1989). The jackknife and the bootstrap for general stationary observations. Annals of Statistics, 17(3), 1217–1241.",
        "McKinney, W. (2022). Python for Data Analysis (3rd ed.). O'Reilly.",
        "Pedregosa, F. et al. (2011). Scikit-learn: Machine Learning in Python. JMLR, 12, 2825–2830.",
        "Документация pandas, NumPy, SciPy, matplotlib, seaborn, scikit-learn, python-pptx, python-docx.",
    ], style="List Number")

    # ---------------- Приложения ----------------
    R.h("Приложение А. Полные таблицы результатов", new_page=True)
    ins_t = d["ins"].reset_index()[["item", "test", "statistic", "p_value", "ci_low", "ci_high"]].copy()
    ins_t["p_value"] = ins_t["p_value"].map(fmt_p)
    R.table(ins_t.round(3), "Все статистические результаты", "notebook 04_inference_tests.ipynb → insights.csv", 8)
    kt = d["kpi"].reset_index()
    kt.columns = ["метрика", "значение"]
    R.table(kt, "Ключевые числа (KPI) — те же, что в дэшборде", "notebook 05_models.ipynb → kpi.csv", 8)

    R.h("Приложение Б. Чеклист покрытия тем (§10 инструкции)", new_page=True)
    check = [
        ("Продукты", "Отчёт PDF/DOCX с главами 1–8", "reports/Final_Report.pdf"),
        ("Продукты", "Дэшборд / презентация", "dashboard/Almaty_Climate_Dashboard.pptx"),
        ("Продукты", "Архив / репозиторий с кодом и данными", INFO.REPO_URL),
        ("Продукты", "README + requirements", "README.md, requirements.txt"),
        ("Продукты", "Restart Kernel → Run All без ошибок", "src/run_notebooks.py (чистое пространство имён)"),
        ("Покрытие", "Вопрос и стейкхолдер", "гл. 1"),
        ("Покрытие", "Импорт и profiling", "гл. 2, notebook 01"),
        ("Покрытие", "Очистка: дубликаты, пропуски, выбросы, типы", "гл. 3, notebook 02"),
        ("Покрытие", "Трансформация: groupby, pivot, признаки, encoding", "гл. 4, notebook 03"),
        ("Покрытие", "EDA + описательные статистики", "гл. 5"),
        ("Покрытие", "≥ 6 визуализаций, ≥ 2 библиотеки", f"{R.fig_n} рисунков; matplotlib + seaborn"),
        ("Покрытие", "Доверительный интервал / bootstrap", "гл. 6.2 (t, bootstrap, block bootstrap, HAC)"),
        ("Покрытие", "≥ 2 проверки гипотез с H0/H1 и интерпретацией", "гл. 6.3–6.8"),
        ("Покрытие", "Регрессия с диагностикой / ограничениями", "гл. 7.1–7.2"),
        ("Покрытие", "Классификация + baseline + split + метрики + tuning", "гл. 7.3"),
        ("Покрытие", "Комментарий про leakage", "гл. 7.3, таблица запрета утечки"),
        ("Покрытие", "Воспроизводимость (raw неизменен, seed, пути)", "гл. 8.5"),
        ("Согласованность", "Одни и те же числа в коде, отчёте и дэшборде", "отчёт и дэшборд читают data/processed/*.csv"),
        ("Согласованность", "Все рисунки подписаны и сохранены из кода", "reports/figures/"),
        ("Согласованность", "Источники данных и литературы указаны", "Список источников"),
        ("Согласованность", "Блок про использование ИИ заполнен", "гл. 8.6"),
    ]
    R.table(pd.DataFrame([("[x]", a, b, c) for a, b, c in check], columns=["", "раздел", "пункт", "где в проекте"]),
            "Заполненный чеклист", "Final Project Instruction, §10", 9, [0.8, 2.6, 6.6, 6.0])

    R.h("Приложение В. Вопросы для самопроверки (§11)", new_page=True)
    R.bullets([
        "**Единица наблюдения?** Один день в ячейке ERA5; для тестов — один год (годовые средние и счётчики).",
        "**Какой столбец нельзя класть в модель?** Любую температуру и всё, что из неё посчитано (t_anom, hdd, hot_day, et0 и т.д.) — это утечка.",
        "**Если удалить выбросы иначе, изменятся ли выводы?** Выбросы не удалялись; удаление экстремумов срезало бы именно сигнал "
        "жары и холода и занизило бы изменение числа жарких дней. Годовые средние к отдельным дням малочувствительны.",
        "**Что отвергается при p = 0.03?** Нулевая гипотеза (например, «средние двух периодов равны») на уровне 5%; это не вероятность того, что H0 верна.",
        f"**Насколько модель лучше глупого правила?** RMSE {num(base_reg.rmse)} → {num(best_reg.rmse)} °C против «нормы месяца»; "
        f"F1 {num(cls.iloc[0].f1, 3)} → {num(best_cls.f1, 3)} против самого частого класса.",
        "**Рекомендация одной фразой:** планировать отопление и защиту от жары по климату последних 30 лет, а не по нормам середины XX века.",
        "**Что сделать одногруппнику, чтобы получить те же числа?** pip install -r requirements.txt и python src/run_notebooks.py --all "
        "(при том же файле data/raw — сверка SHA-256).",
    ])


# ======================================================================
# Сборка: DOCX → (PDF + оглавление с номерами страниц)
# ======================================================================
def _to_pdf(docx: Path, outdir: Path) -> Path | None:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return None
    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(docx)],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
    pdf = outdir / (docx.stem + ".pdf")
    return pdf if pdf.exists() else None


def _heading_pages(pdf: Path, headings) -> list[tuple[int, str, int]]:
    try:
        from pypdf import PdfReader
        pages = [pg.extract_text() or "" for pg in PdfReader(str(pdf)).pages]
    except Exception:
        out = subprocess.run(["pdftotext", "-layout", str(pdf), "-"], capture_output=True, text=True).stdout
        pages = out.split("\f")
    norm = [re.sub(r"\s+", " ", t) for t in pages]
    # первая страница основного текста — где начинается текст главы 1 (а не строка оглавления)
    body_start = next((i for i, t in enumerate(norm) if "крупнейший город Казахстана" in t), 3)
    res, start, after_toc = [], 0, False
    for level, text in headings:
        if level == 0:
            after_toc, start = True, body_start
            continue
        if level > 2:
            continue
        key = re.sub(r"\s+", " ", text)[:40]
        page = next((i + 1 for i in range(start, len(norm)) if key in norm[i]), start + 1)
        start = page - 1
        res.append((level, text, page))
    return res


def build() -> Path:
    d = load()
    R = Report()
    write(R, d)
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        # проход 1: оглавление-заглушка той же длины, что и итоговое → узнаём номера страниц
        stub = [(lvl, txt, 0) for lvl, txt in R.headings if 0 < lvl <= 2]
        R1 = Report(); write(R1, d, toc_entries=stub); R1.save(tmp / "pass1.docx")
        pdf = _to_pdf(tmp / "pass1.docx", tmp)
        if pdf is None:
            # без LibreOffice: поле TOC, Word обновит его сам
            R.save(P.REPORT_DOCX)
            print("saved", P.REPORT_DOCX.relative_to(P.ROOT), "(PDF: откройте в Word → обновить оглавление → Сохранить как PDF)")
            return P.REPORT_DOCX
        entries = _heading_pages(pdf, R1.headings)
        # проход 2: настоящие номера страниц (вёрстка не меняется — длина оглавления та же)
        R2 = Report(); write(R2, d, toc_entries=entries); R2.save(P.REPORT_DOCX)
        pdf2 = _to_pdf(P.REPORT_DOCX, tmp)
        shutil.copy(pdf2, P.REPORT_PDF)
    print("saved", P.REPORT_DOCX.relative_to(P.ROOT), "and", P.REPORT_PDF.relative_to(P.ROOT))
    return P.REPORT_PDF


if __name__ == "__main__":
    build()
