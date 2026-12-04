"""Скачивание исторических дневных данных Open-Meteo для Алматы.

Источник: Open-Meteo Historical Weather API (реанализ ERA5, 1940 — н.в.)
Документация: https://open-meteo.com/en/docs/historical-weather-api
Лицензия данных: CC BY 4.0 (нужно ссылаться на Open-Meteo и ERA5 / Copernicus).

Запуск из корня проекта:
    python src/download_data.py            # скачать, если файла ещё нет
    python src/download_data.py --force    # перекачать заново
    python src/download_data.py --verify   # сверить SHA-256 с манифестом
    python src/download_data.py --url      # показать ссылку (можно открыть в браузере)
    python src/download_data.py --from-file ~/Downloads/archive.json
                                           # если API недоступен из Python: скачайте
                                           # ответ по ссылке в браузере и импортируйте

Ответ API сохраняется в data/raw/ байт-в-байт (без правок), рядом пишется
manifest: URL, параметры, дата выгрузки (UTC), размер и SHA-256.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import sys
import time
import urllib.parse
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from src.paths import RAW_JSON, RAW_MANIFEST, ensure_output_dirs  # noqa: E402

BASE_URL = "https://archive-api.open-meteo.com/v1/archive"

# Центр Алматы (≈ площадь Республики). Сетка ERA5 ~ 0.25° (~25 км),
# поэтому это значение ячейки реанализа, а не конкретной метеостанции.
LATITUDE = 43.2389
LONGITUDE = 76.8897

START_DATE = "1940-01-01"
END_DATE = "2025-12-31"  # только полные годы; 2026 ещё не закончился

DAILY_VARS = [
    "weather_code",
    "temperature_2m_max",
    "temperature_2m_min",
    "temperature_2m_mean",
    "apparent_temperature_mean",
    "precipitation_sum",
    "rain_sum",
    "snowfall_sum",
    "precipitation_hours",
    "wind_speed_10m_max",
    "wind_direction_10m_dominant",
    "shortwave_radiation_sum",
    "et0_fao_evapotranspiration",
]

PARAMS = {
    "latitude": LATITUDE,
    "longitude": LONGITUDE,
    "start_date": START_DATE,
    "end_date": END_DATE,
    "daily": ",".join(DAILY_VARS),
    "timezone": "Asia/Almaty",
    # Одна модель на весь период, чтобы ряд был однородным:
    # best_match с 1950 г. подмешивает ERA5-Land, а это даёт «ступеньку».
    "models": "era5",
}


def build_url() -> str:
    return f"{BASE_URL}?{urllib.parse.urlencode(PARAMS)}"


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def download(force: bool = False, retries: int = 3) -> Path:
    ensure_output_dirs()
    if RAW_JSON.exists() and not force:
        print(f"{RAW_JSON.name} уже есть — пропускаю (используйте --force)")
        return RAW_JSON

    url = build_url()
    req = urllib.request.Request(url, headers={"User-Agent": "ANL6301-student-project"})
    last_err = None
    for attempt in range(1, retries + 1):
        try:
            print(f"запрос {attempt}/{retries}: {url[:110]}...")
            with urllib.request.urlopen(req, timeout=180) as resp:
                body = resp.read()
            payload = json.loads(body)
            if payload.get("error"):
                raise RuntimeError(payload.get("reason"))
            break
        except Exception as exc:  # сеть, лимит API, таймаут
            last_err = exc
            print("  ошибка:", exc)
            time.sleep(5 * attempt)
    else:
        raise SystemExit(f"Не удалось скачать данные: {last_err}")

    return save_raw(body, payload, how="python urllib")


def save_raw(body: bytes, payload: dict, how: str) -> Path:
    ensure_output_dirs()
    RAW_JSON.write_bytes(body)  # байт-в-байт, без переформатирования
    manifest = {
        "how": how,
        # Координаты/высота ЯЧЕЙКИ реанализа, которые вернул API (не равны запрошенным)
        "grid_latitude": payload.get("latitude"),
        "grid_longitude": payload.get("longitude"),
        "grid_elevation_m": payload.get("elevation"),
        "source": "Open-Meteo Historical Weather API (ERA5 reanalysis)",
        "docs": "https://open-meteo.com/en/docs/historical-weather-api",
        "license": "CC BY 4.0 — Open-Meteo.com; Copernicus Climate Change Service (ERA5)",
        "url": build_url(),
        "params": PARAMS,
        "downloaded_at_utc": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "file": RAW_JSON.name,
        "bytes": RAW_JSON.stat().st_size,
        "sha256": sha256(RAW_JSON),
        "n_days": len(payload["daily"]["time"]),
    }
    RAW_MANIFEST.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"сохранено: {RAW_JSON.name} ({manifest['bytes']:,} байт, {manifest['n_days']} дней)")
    print("sha256:", manifest["sha256"])
    print(f"ячейка ERA5: {manifest['grid_latitude']}, {manifest['grid_longitude']}, высота {manifest['grid_elevation_m']} м")
    return RAW_JSON


def import_file(path: str) -> Path:
    """Импорт JSON, скачанного вручную по ссылке из --url."""
    body = Path(path).expanduser().read_bytes()
    payload = json.loads(body)
    if "daily" not in payload:
        raise SystemExit("В файле нет блока 'daily' — это не ответ Open-Meteo archive API")
    return save_raw(body, payload, how=f"manual browser download, imported from {Path(path).name}")


def verify() -> bool:
    manifest = json.loads(RAW_MANIFEST.read_text(encoding="utf-8"))
    ok = sha256(RAW_JSON) == manifest["sha256"]
    print("SHA-256 совпадает" if ok else "ВНИМАНИЕ: файл в data/raw изменён!")
    return ok


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--force", action="store_true")
    ap.add_argument("--verify", action="store_true")
    ap.add_argument("--url", action="store_true")
    ap.add_argument("--from-file")
    args = ap.parse_args()
    if args.url:
        print(build_url())
        sys.exit(0)
    if args.from_file:
        import_file(args.from_file)
        sys.exit(0)
    if args.verify:
        sys.exit(0 if verify() else 1)
    download(force=args.force)
