"""
Скрипт очистки данных ДТП Армении для построения карты.
Геокодинг через Google Maps API.

Установка зависимостей:
    pip install pandas openpyxl requests tqdm

Запуск:
    python3 clean_dtp_google.py

Перед запуском укажите ваш Google API ключ ниже (GOOGLE_API_KEY).
Получить ключ: https://console.cloud.google.com → APIs → Geocoding API
"""

import pandas as pd
import requests
import re
import time
import json
import os
from pathlib import Path

# ─────────────────────────────────────────────
# ⚙️  НАСТРОЙКИ — измените под себя
# ─────────────────────────────────────────────

GOOGLE_API_KEY = "GOOGLE_API_KEY"   # ← вставьте ваш ключ

INPUT_FILE     = "datasample.xlsx"
OUTPUT_FILE    = "dtp_clean.csv"
OUTPUT_NOGEO   = "dtp_no_coords.csv"
CACHE_FILE     = "geocode_cache.json"  # кэш запросов — при повторном запуске не тратит деньги

# Параллельность: сколько запросов слать одновременно (Google позволяет до 50/сек)
# При 1 — надёжно, при 10 — в ~10x быстрее
REQUESTS_PER_SECOND = 10

# ─────────────────────────────────────────────
# 1. ЗАГРУЗКА
# ─────────────────────────────────────────────

print("⏳ Загрузка файла...")
df = pd.read_excel(INPUT_FILE, engine="openpyxl")
df.columns = ["date", "time", "accident_type", "place", "dead", "injured", "city", "district", "street"]
print(f"✅ Загружено строк: {len(df)}")


# ─────────────────────────────────────────────
# 2. БАЗОВАЯ ОЧИСТКА
# ─────────────────────────────────────────────

df.dropna(how="all", inplace=True)
df.dropna(subset=["date", "city"], inplace=True)

df["date"]    = pd.to_datetime(df["date"], errors="coerce")
df["dead"]    = pd.to_numeric(df["dead"], errors="coerce").fillna(0).astype(int)
df["injured"] = pd.to_numeric(df["injured"], errors="coerce").fillna(0).astype(int)
df["year"]    = df["date"].dt.year
df["month"]   = df["date"].dt.month
df["hour"]    = pd.to_numeric(
    df["time"].astype(str).str.extract(r"(\d{1,2}):\d{2}")[0],
    errors="coerce"
)

print(f"✅ После базовой очистки: {len(df)} строк")


# ─────────────────────────────────────────────
# 3. ОЧИСТКА УЛИЦ
# ─────────────────────────────────────────────

def clean_street(val):
    if pd.isna(val):
        return None
    val = str(val).strip()
    if re.fullmatch(r"\d+", val):   # просто цифра — не улица
        return None
    return val

df["street"] = df["street"].apply(clean_street)


# ─────────────────────────────────────────────
# 4. ОПРЕДЕЛЕНИЕ ШОССЕ И КМ-МАРКЕРОВ
# ─────────────────────────────────────────────

HIGHWAY_PATTERN = re.compile(r"Մ\s*[-–]\s*(\d+)|Հ\s*[-–]\s*(\d+)", re.IGNORECASE)

def extract_highway(street):
    if pd.isna(street):
        return None
    m = HIGHWAY_PATTERN.search(str(street))
    if m:
        num    = m.group(1) or m.group(2)
        prefix = "M" if m.group(1) else "H"
        return f"{prefix}-{num}"
    return None

def extract_km(place):
    if pd.isna(place):
        return None
    val = str(place).strip()
    if re.fullmatch(r"\d+(\.\d+)?", val):
        return float(val)
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:կմ|km)", val, re.IGNORECASE)
    if m:
        return float(m.group(1))
    return None

df["highway_code"] = df["street"].apply(extract_highway)
df["highway_km"]   = df["place"].apply(extract_km)
df["is_highway"]   = df["highway_code"].notna()

print(f"\n📊 Статистика локаций:")
print(f"   Городские ДТП:  {(~df['is_highway']).sum():>6}")
print(f"   На шоссе:       {df['is_highway'].sum():>6}")


# ─────────────────────────────────────────────
# 5. ПОСТРОЕНИЕ ЗАПРОСОВ ДЛЯ GOOGLE
# ─────────────────────────────────────────────

def build_geocode_query(row):
    """
    Строит строку запроса.
    Стратегия (от точного к общему):
      1. Улица + Город + Армения         → точность ~100м
      2. Шоссе + км + Армения            → точность ~300м
      3. Шоссе + Армения                 → точность ~город вдоль трассы
      4. Город + Армения                 → точность ~центр города
      5. Район + Армения                 → fallback
    """
    city     = str(row["city"]).strip()     if pd.notna(row["city"])     else ""
    district = str(row["district"]).strip() if pd.notna(row["district"]) else ""
    street   = str(row["street"]).strip()   if pd.notna(row["street"])   else ""

    if street and not row["is_highway"]:
        # Городская улица — самый точный вариант
        return f"{street}, {city}, Armenia"

    elif row["is_highway"]:
        code = row["highway_code"]
        if pd.notna(row["highway_km"]):
            # Шоссе с километром — Google хорошо понимает "M2 highway km 68 Armenia"
            return f"Armenia highway {code} km {int(row['highway_km'])}"
        else:
            return f"Armenia highway {code}"

    elif city:
        return f"{city}, Armenia"

    else:
        return f"{district}, Armenia"


def geocode_precision(row):
    if pd.notna(row["street"]) and not row["is_highway"]:
        return "street"
    elif row["is_highway"] and pd.notna(row["highway_km"]):
        return "highway_km"
    elif row["is_highway"]:
        return "highway"
    elif pd.notna(row["city"]):
        return "city"
    else:
        return "district"


df["geocode_query"] = df.apply(build_geocode_query, axis=1)
df["geo_precision"] = df.apply(geocode_precision, axis=1)

print(f"\n📍 Уровни точности геокодинга:")
print(df["geo_precision"].value_counts().to_string())


# ─────────────────────────────────────────────
# 6. GOOGLE GEOCODING API
# ─────────────────────────────────────────────

def google_geocode(query: str, api_key: str) -> dict | None:
    """
    Один запрос к Google Geocoding API.
    Возвращает словарь с lat, lon, formatted_address, location_type
    или None если ничего не найдено.

    location_type:
      ROOFTOP           — точный адрес дома (~5м)
      RANGE_INTERPOLATED — интерполяция на улице (~50м)
      GEOMETRIC_CENTER  — центр улицы/района (~200м)
      APPROXIMATE       — приблизительно (~1км+)
    """
    url = "https://maps.googleapis.com/maps/api/geocode/json"
    params = {
        "address":  query,
        "key":      api_key,
        "language": "hy",          # армянский → лучше распознаёт армянские топонимы
        "region":   "am",          # подсказка: Армения
    }
    try:
        r = requests.get(url, params=params, timeout=10)
        data = r.json()
        if data["status"] == "OK" and data["results"]:
            result = data["results"][0]
            loc = result["geometry"]["location"]
            return {
                "lat":               loc["lat"],
                "lon":               loc["lng"],
                "formatted_address": result.get("formatted_address", ""),
                "location_type":     result["geometry"].get("location_type", ""),
                "place_id":          result.get("place_id", ""),
            }
        elif data["status"] == "ZERO_RESULTS":
            return None
        elif data["status"] in ("OVER_QUERY_LIMIT", "REQUEST_DENIED"):
            print(f"\n❌ Google API ошибка: {data['status']}")
            print("   Проверьте ключ и лимиты в Google Cloud Console.")
            raise RuntimeError(data["status"])
        else:
            return None
    except requests.RequestException as e:
        print(f"\n⚠️ Сетевая ошибка: {e}")
        return None


def run_geocoding(df, api_key, cache_file):
    """
    Геокодирует все уникальные запросы.
    Кэширует результаты в JSON — при повторном запуске не тратит API-кредиты.
    """
    # Загрузить кэш если есть
    cache = {}
    if Path(cache_file).exists():
        with open(cache_file, "r", encoding="utf-8") as f:
            cache = json.load(f)
        print(f"📂 Загружен кэш: {len(cache)} запросов")

    unique_queries = [q for q in df["geocode_query"].dropna().unique() if q not in cache]
    print(f"🌍 Новых запросов к Google: {len(unique_queries)}")

    if not unique_queries:
        print("✅ Все запросы уже в кэше!")
        return cache

    # Подсчёт ориентировочной стоимости
    cost = len(unique_queries) * 0.005  # $0.005 за запрос
    print(f"💰 Ориентировочная стоимость: ~${cost:.2f}")
    print(f"   (новые аккаунты Google получают $200 бесплатно)")

    try:
        from tqdm import tqdm
        iterator = tqdm(unique_queries, desc="Геокодинг")
    except ImportError:
        iterator = unique_queries
        print("   (установите tqdm для прогресс-бара: pip install tqdm)")

    delay = 1.0 / REQUESTS_PER_SECOND
    failed = []
    saved_count = 0

    for query in iterator:
        result = google_geocode(query, api_key)
        cache[query] = result
        if result is None:
            failed.append(query)
        time.sleep(delay)

        # Сохранять кэш каждые 500 запросов на случай прерывания
        saved_count += 1
        if saved_count % 500 == 0:
            with open(cache_file, "w", encoding="utf-8") as f:
                json.dump(cache, f, ensure_ascii=False, indent=2)

    # Финальное сохранение кэша
    with open(cache_file, "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, indent=2)

    success_rate = (len(unique_queries) - len(failed)) / max(len(unique_queries), 1) * 100
    print(f"\n✅ Геокодировано: {len(unique_queries) - len(failed)}/{len(unique_queries)} ({success_rate:.1f}%)")

    if failed:
        print(f"❌ Не найдено: {len(failed)} запросов")
        print("   Примеры:", failed[:5])

    return cache


# ─────────────────────────────────────────────
# 7. ЗАПУСК ГЕОКОДИНГА
# ─────────────────────────────────────────────

if GOOGLE_API_KEY == "YOUR_API_KEY_HERE":
    print("\n⚠️  API-ключ не указан. Геокодинг пропущен.")
    print("   Укажите GOOGLE_API_KEY в начале скрипта.")
    print("   Получить ключ: https://console.cloud.google.com → APIs → Geocoding API")
    cache = {}
else:
    cache = run_geocoding(df, GOOGLE_API_KEY, CACHE_FILE)

# Применить результаты из кэша к датафрейму
def get_coord(query, field):
    result = cache.get(query)
    if result and isinstance(result, dict):
        return result.get(field)
    return None

df["lat"]               = df["geocode_query"].apply(lambda q: get_coord(q, "lat"))
df["lon"]               = df["geocode_query"].apply(lambda q: get_coord(q, "lon"))
df["google_address"]    = df["geocode_query"].apply(lambda q: get_coord(q, "formatted_address"))
df["google_precision"]  = df["geocode_query"].apply(lambda q: get_coord(q, "location_type"))

# Распределение типов точности от Google
if df["google_precision"].notna().any():
    print(f"\n🎯 Точность Google:")
    print(df["google_precision"].value_counts().to_string())


# ─────────────────────────────────────────────
# 8. ЭКСПОРТ
# ─────────────────────────────────────────────

FINAL_COLUMNS = [
    "date", "year", "month", "hour",
    "accident_type",
    "dead", "injured",
    "city", "district",
    "street", "place",
    "is_highway", "highway_code", "highway_km",
    "geo_precision",     # наш уровень: street / highway_km / city
    "google_precision",  # уровень от Google: ROOFTOP / RANGE_INTERPOLATED / etc
    "geocode_query",
    "google_address",
    "lat", "lon",
]

df_out = df[FINAL_COLUMNS]

df_out.to_csv(OUTPUT_FILE, index=False, encoding="utf-8-sig")
print(f"\n💾 Сохранено: {OUTPUT_FILE} ({len(df_out)} строк)")

no_coords = df_out[df_out["lat"].isna()]
no_coords.to_csv(OUTPUT_NOGEO, index=False, encoding="utf-8-sig")
print(f"💾 Без координат: {OUTPUT_NOGEO} ({len(no_coords)} строк)")


# ─────────────────────────────────────────────
# 9. ИТОГОВАЯ СВОДКА
# ─────────────────────────────────────────────

total = len(df_out)
with_coords = df_out["lat"].notna().sum()

print("\n" + "="*50)
print("📊 ИТОГОВАЯ СВОДКА")
print("="*50)
print(f"Всего ДТП:        {total}")
print(f"С координатами:   {with_coords}  ({100*with_coords/total:.1f}%)")
print(f"Без координат:    {total - with_coords}")
print(f"\nПо типам ДТП:")
print(df_out["accident_type"].value_counts().to_string())
print(f"\nПо годам:")
print(df_out["year"].value_counts().sort_index().to_string())
