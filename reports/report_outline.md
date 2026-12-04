# Карта отчёта: глава → откуда числа

Сам отчёт генерируется: `python src/build_report.py` → `reports/Final_Report.docx/.pdf`. Перечитайте его и дополните своими словами.

Числа переносить только из вывода ноутбуков / `data/processed/*.csv` / `reports/summary.md`.
Подпись рисунка: «Рисунок N. Название; notebook 03_transform_eda.ipynb, рис. X».

| Глава отчёта | Источник | Рисунки / таблицы |
|---|---|---|
| Аннотация | `reports/summary.md` | 2–3 главных числа: тренд, разница периодов, жаркие дни |
| 1. Постановка задачи | README (вопрос, подвопросы, заказчик) | — |
| 2. Данные и импорт | 01_ingest_profile, `download_manifest.json`, `profile_raw.csv` | таблица-словарь переменных |
| 3. Очистка и качество | 02_clean, `quality.csv`, `dirty_examples.csv` | таблица «до / после» |
| 4. Трансформация и признаки | 03 (разделы 1–4), `pivot_decade_season.csv` | таблица признаков, pivot |
| 5. EDA и визуализация | 03 (разделы 5–6), `descriptive_stats.csv` | рис. 01–10 (10 = сравнение matplotlib vs seaborn) |
| 6. Статистический вывод | 04, `insights.csv`, `seasonal_trends.csv` | рис. 11–12 |
| 7. Модели | 05, `regression_*.csv`, `classification_metrics.csv`, `confusion_matrix.csv` | рис. 13–15 |
| 8. Результаты, ограничения, воспроизводимость, ИИ | `kpi.csv`, README | — |
| Приложение | чеклист §10 инструкции | полные таблицы метрик |

## Источники (пример оформления, APA)

- Zippenfenig, P. (2023). *Open-Meteo.com Weather API* [Computer software]. Zenodo. https://doi.org/10.5281/zenodo.7970649
- Hersbach, H. et al. (2020). The ERA5 global reanalysis. *Quarterly Journal of the Royal Meteorological Society, 146*(730), 1999–2049. https://doi.org/10.1002/qj.3803
- Hersbach, H. et al. (2023). *ERA5 hourly data on single levels from 1940 to present* [Data set]. ECMWF / Copernicus CDS. https://doi.org/10.24381/cds.adbb2d47
- Open-Meteo. Historical Weather API documentation. https://open-meteo.com/en/docs/historical-weather-api
- WMO (2017). *WMO Guidelines on the Calculation of Climate Normals* (WMO-No. 1203).
