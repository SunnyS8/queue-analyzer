# -*- coding: utf-8 -*-
"""
queue_analyzer.py — автономная версия пайплайна (один файл, без файлов проекта).

Что делает: из двух CSV (справочник магазинов + чеки) считает периоды очереди
на кассах и собирает живой Excel-отчёт из 6 листов (описание, SQL, данные,
очередь, сводка, пример) — сводки остаются формулами Excel, не значениями.

Запуск:
    python queue_analyzer.py --validate   # собрать + сверить с эталоном
    python queue_analyzer.py              # просто собрать отчёт

Зависимости: pandas, openpyxl. Параметры: --data-dir, --targets, --out и др.
Этот файл собран из модулей проекта скриптом build_singlefile.py.
"""


# ==================== config.py ====================
from pathlib import Path

class config:
    """Конфигурация пайплайна (в собранном файле — namespace)."""
    # --- Данные (откуда читать CSV) ---
    DATA_DIR = Path(r"C:\Users\Александра\Downloads")
    STORES_FILE = "store_stores.csv"
    CHECKS_FILE = "store_checkout_queues.csv"

    # --- Условия задачи ---
    TARGET_STORES = [98451680, 12864064]   # магазины для расчёта
    EXAMPLE_STORE = 12864064               # магазин листа «Пример»
    EXAMPLE_DAY = "2024-12-04"             # день листа «Пример» (yyyy-mm-dd)

    # --- Форматы ---
    CSV_ENCODING = "utf-8-sig"
    SOURCE_DT_FORMAT = "%d.%m.%Y %H:%M:%S"  # формат дат в исходных CSV
    EXCEL_DT_FORMAT = "DD\\.MM\\.YYYY\\ HH:MM:SS"  # формат дат в Excel (проверен: файл открывается)

    # --- Выход ---
    PROJECT_DIR = Path(__file__).resolve().parent
    OUTPUT_DIR = PROJECT_DIR / "output"
    OUTPUT_NAME = "queue_report.xlsx"

# ==================== ingest.py ====================
# -*- coding: utf-8 -*-
"""Слой загрузки: чтение CSV, фильтр по целевым магазинам, склейка, нормализация.

Вход : store_stores.csv (справочник) + store_checkout_queues.csv (чеки).
Выход : таблица чеков целевых магазинов ровно с 8 полями задания
        + метаданные (сколько строк, период, счётчики по магазинам).
"""
from pathlib import Path

import pandas as pd


# 8 полей задания в заданном порядке
DATA_COLUMNS = [
    "checks_number",
    "store_id",
    "employees_id",
    "quantity",
    "selling_price",
    "checkout_id",
    "start_operation_dt",
    "end_operation_dt",
]


def load_dataset(data_dir: Path = None, target_stores = None) -> dict:
    """Читает оба CSV, склеивает по store_uuid, фильтрует целевые магазины.

    Возвращает dict: checks (DataFrame), meta (dict).
    """
    data_dir = Path(data_dir or config.DATA_DIR)
    target_stores = list(target_stores or config.TARGET_STORES)

    stores = pd.read_csv(data_dir / config.STORES_FILE, encoding=config.CSV_ENCODING)

    # uuid целевых магазинов
    target_map = stores.loc[
        stores["store_id"].isin(target_map_ids := set(target_stores)),
        ["store_id", "store_uuid"],
    ]
    if len(target_map) != len(target_map_ids):
        missing = target_map_ids - set(target_map["store_id"])
        raise ValueError(f"В справочнике нет целевых магазинов: {sorted(missing)}")

    checks = pd.read_csv(
        data_dir / config.CHECKS_FILE,
        encoding=config.CSV_ENCODING,
        dtype={"store_uuid": "string", "checkout_id1": "string"},
    )
    n_checks_all = len(checks)

    # даты: источник dd.mm.yyyy hh:mm:ss; bad-строки считаем, но не роняем
    checks["start_operation_dt"] = pd.to_datetime(
        checks["start_operation_dt"], format=config.SOURCE_DT_FORMAT, errors="coerce"
    )
    checks["end_operation_dt"] = pd.to_datetime(
        checks["end_operation_dt"], format=config.SOURCE_DT_FORMAT, errors="coerce"
    )
    n_bad_dates = int(
        checks["start_operation_dt"].isna().sum() + checks["end_operation_dt"].isna().sum()
    )
    date_min = checks["start_operation_dt"].min()
    date_max = checks["end_operation_dt"].max()

    # склейка: чеки -> справочник (внутреннее соединение по store_uuid)
    df = checks.merge(target_map, on="store_uuid", how="inner")

    # ровно 8 полей в заданном порядке, checkout_id1 -> checkout_id
    df = df[
        [
            "checks_number",
            "store_id",
            "employees_id",
            "quantity",
            "selling_price",
            "checkout_id1",
            "start_operation_dt",
            "end_operation_dt",
        ]
    ].rename(columns={"checkout_id1": "checkout_id"})

    # типы: числа — числа, checkout_id — текст (как в Power Query)
    for col in ("checks_number", "employees_id", "quantity"):
        df[col] = pd.to_numeric(df[col], errors="coerce").astype("Int64")
    df["selling_price"] = pd.to_numeric(df["selling_price"], errors="coerce")
    df["store_id"] = df["store_id"].astype("int64")

    # порядок как в SQL: ORDER BY store_id, start_operation_dt
    df = df.sort_values(["store_id", "start_operation_dt"], kind="stable").reset_index(drop=True)

    # бросаем строки без дат (их у нас нет, но защита)
    df = df.dropna(subset=["start_operation_dt", "end_operation_dt"]).reset_index(drop=True)

    meta = {
        "data_dir": str(data_dir),
        "n_stores_ref": int(len(stores)),
        "n_checks_all": int(n_checks_all),
        "n_rows": int(len(df)),
        "n_bad_dates": n_bad_dates,
        "date_min": date_min,
        "date_max": date_max,
        "per_store": df.groupby("store_id").size().to_dict(),
    }
    return {"checks": df, "meta": meta}



# ==================== engine.py ====================
# -*- coding: utf-8 -*-
"""Движок расчёта периодов очереди (sweep line) + сводка + день-пример + качество.

Определение очереди (по заданию):
    в данных есть только интервалы обработки чеков, поэтому операционный признак
    очереди — все кассы магазина, работавшие в этот день, заняты одновременно.

Алгоритм:
    1) каждый чек -> два события: начало (+1), конец (-1);
    2) сортировка по времени, на одной секунде конец идёт перед началом;
    3) бегущая сумма = число одновременно занятых касс;
    4) порог = открытые кассы в день (кассы с >=1 чеком за день);
    5) период = интервал, где занятых >= открытых; выход из состояния
       фиксируется на событии-конце; смежные периоды склеиваются.
"""
import numpy as np
import pandas as pd


def compute_periods(checks: pd.DataFrame) -> pd.DataFrame:
    """Возвращает DataFrame: store_id, queue_start, queue_end, open_tills,
    peak_busy, sec — периоды очереди по каждому (магазин, день)."""
    df = checks[["store_id", "checkout_id", "start_operation_dt", "end_operation_dt"]].copy()
    df["_day"] = df["start_operation_dt"].dt.date

    rows = []
    for (store_id, _day), g in df.groupby(["store_id", "_day"], sort=True):
        open_tills = int(g["checkout_id"].nunique())
        if open_tills == 0:
            continue

        n = len(g)
        ts = np.concatenate(
            [g["start_operation_dt"].to_numpy(), g["end_operation_dt"].to_numpy()]
        )
        # kind: 1 = начало, 0 = конец (конец раньше начала на одной секунде)
        kind = np.concatenate([np.ones(n, dtype=np.int8), np.zeros(n, dtype=np.int8)])

        # сортировка: первичная — время, вторичная — конец(0) перед началом(1)
        idx = np.argsort(kind, kind="stable")
        idx = idx[np.argsort(ts[idx], kind="stable")]
        ts, kind = ts[idx], kind[idx]

        busy = np.cumsum(np.where(kind == 1, 1, -1))
        is_q = busy == open_tills
        prev_q = np.concatenate([[False], is_q[:-1]])

        start_idx = np.flatnonzero(is_q & ~prev_q)   # вход в очередь
        end_idx = np.flatnonzero(~is_q & prev_q)     # выход из очереди

        pairs = [(ts[s], ts[e]) for s, e in zip(start_idx, end_idx)]
        # защита: незакрытый период (данные оборвались) — закрываем на последнем событии
        if len(start_idx) > len(end_idx):
            pairs.append((ts[start_idx[-1]], ts[-1]))

        # склейка смежных периодов: следующий начинается не позже, чем закончился
        merged = []
        for s, e in pairs:
            if merged and s <= merged[-1][1]:
                if e > merged[-1][1]:
                    merged[-1][1] = e
            else:
                merged.append([s, e])

        for s, e in merged:
            sec = (np.datetime64(e) - np.datetime64(s)) / np.timedelta64(1, "s")
            rows.append(
                {
                    "store_id": int(store_id),
                    "queue_start": pd.Timestamp(s),
                    "queue_end": pd.Timestamp(e),
                    "open_tills": open_tills,
                    # во время очереди заняты ВСЕ открытые кассы, поэтому peak = open
                    "peak_busy": open_tills,
                    "sec": float(sec),
                }
            )

    out = pd.DataFrame(
        rows,
        columns=["store_id", "queue_start", "queue_end", "open_tills", "peak_busy", "sec"],
    )
    return out.sort_values(["store_id", "queue_start"], kind="stable").reset_index(drop=True)


def summarize(periods: pd.DataFrame, target_stores) -> list:
    """Итоги по каждому целевому магазину: число периодов, сумма и максимум секунд."""
    result = []
    for store in target_stores:
        p = periods[periods["store_id"] == store]
        if len(p):
            i_max = p["sec"].idxmax()
            result.append(
                {
                    "store_id": int(store),
                    "n_periods": int(len(p)),
                    "total_sec": float(p["sec"].sum()),
                    "max_sec": float(p.loc[i_max, "sec"]),
                    "max_start": p.loc[i_max, "queue_start"],
                    "max_end": p.loc[i_max, "queue_end"],
                }
            )
        else:
            result.append(
                {
                    "store_id": int(store),
                    "n_periods": 0,
                    "total_sec": 0.0,
                    "max_sec": 0.0,
                    "max_start": None,
                    "max_end": None,
                }
            )
    return result


def example_stats(checks: pd.DataFrame, periods: pd.DataFrame, store: int, day: str) -> dict:
    """Статистика дня-примера: чеки, открытые кассы, флаги очереди —
    та же логика, что в живых формулах листа «Пример»."""
    day_ts = pd.Timestamp(day)
    g = checks[
        (checks["store_id"] == store)
        & (checks["start_operation_dt"].dt.date == day_ts.date())
    ].copy()

    n = int(len(g))
    if n == 0:
        return {"n_checks": 0}

    open_tills = int(g["checkout_id"].nunique())
    starts = g["start_operation_dt"].to_numpy()
    ends = g["end_operation_dt"].to_numpy()
    t = starts
    # занято касс на момент начала чека: start <= t < end (включая сам чек)
    busy = ((starts[None, :] <= t[:, None]) & (ends[None, :] > t[:, None])).sum(axis=1)
    flags = busy >= open_tills
    n_flags = int(flags.sum())
    flagged_starts = g.loc[flags, "start_operation_dt"]
    n_distinct_starts = int(flagged_starts.nunique())

    # сколько периодов очереди движок насчитал в этот же день
    p = periods[
        (periods["store_id"] == store) & (periods["queue_start"].dt.date == day_ts.date())
    ]

    return {
        "n_checks": n,
        "open_tills": open_tills,
        "n_flags": n_flags,
        "n_distinct_starts": n_distinct_starts,
        "n_periods_in_day": int(len(p)),
        "flagged_starts": flagged_starts,
    }


def data_quality(checks: pd.DataFrame) -> dict:
    """Качество данных: длительности чеков, пересечения на одной кассе, неполные дни."""
    dur = (checks["end_operation_dt"] - checks["start_operation_dt"]).dt.total_seconds()

    # пересечения интервалов на одной кассе (внутри магазина)
    s = checks.sort_values(["store_id", "checkout_id", "start_operation_dt"], kind="stable")
    prev_end = s.groupby(["store_id", "checkout_id"])["end_operation_dt"].transform(
        lambda x: x.shift().cummax()
    )
    overlaps = int((s["start_operation_dt"] < prev_end).sum())

    # дни с подозрительно малым числом чеков (неполные выгрузки)
    daily = checks.groupby(checks["start_operation_dt"].dt.date).size()
    med = float(daily.median())
    low = daily[daily < 0.5 * med]

    # открытые кассы по магазинам (весь период)
    tills = checks.groupby("store_id")["checkout_id"].nunique().to_dict()

    return {
        "dur_min": float(dur.min()),
        "dur_max": float(dur.max()),
        "dur_median": float(dur.median()),
        "same_till_overlaps": overlaps,
        "median_daily": med,
        "low_days": low,
        "tills_per_store": {int(k): int(v) for k, v in tills.items()},
        "n_days": int(len(daily)),
    }

# ==================== description.py ====================
# -*- coding: utf-8 -*-
"""Генерация текста листа «Описание» из фактических чисел расчёта.

Текст структурно повторяет решение тестового задания, но честно описывает
именно пайплайн (pandas вместо Power Query): что читается, как склеивается,
как считается очередь, что получилось и как обновить.
"""
import datetime as dt



def _num(n) -> str:
    """1064703 -> '1 064 703'."""
    try:
        return f"{int(round(float(n))):,}".replace(",", " ")
    except (TypeError, ValueError):
        return str(n)


def _sec(n) -> str:
    """Секунды целым, если близко к целому."""
    f = float(n)
    if abs(f - round(f)) < 1e-6:
        return _num(int(round(f)))
    return _num(int(f))


def _min_total(n) -> str:
    """336 сек -> '5,6' (минуты, запятая)."""
    return f"{float(n) / 60:.1f}".replace(".", ",")


def _plural(n: int, forms) -> str:
    """forms = (один, мало, много): plural(3, ('период','периода','периодов')) -> 'периода'."""
    n10, n100 = n % 10, n % 100
    if n10 == 1 and n100 != 11:
        return forms[0]
    if 2 <= n10 <= 4 and not 12 <= n10 <= 14 and not 12 <= n100 <= 14:
        return forms[1]
    return forms[2]


def _d(ts) -> str:
    if ts is None:
        return "—"
    if isinstance(ts, str):
        ts = dt.datetime.fromisoformat(ts)
    return ts.strftime("%d.%m.%Y %H:%M:%S")


def _day_range(low) -> str:
    """Серия неполных дней -> '21.11.2024–26.11.2024 (12–18 чеков в день)'."""
    if len(low) == 0:
        return ""
    days = sorted(low.index)
    counts = sorted(int(v) for v in low.values)
    a, b = days[0], days[-1]
    left = a.strftime("%d.%m.%Y")
    right = b.strftime("%d.%m.%Y")
    span = left if left == right else f"{left}–{right}"
    cnt = _num(counts[0]) if counts[0] == counts[-1] else f"{_num(counts[0])}–{_num(counts[-1])}"
    return f"{span} ({cnt} {_plural(counts[0], ('чек', 'чека', 'чеков'))} в день)"


def build_description(meta: dict, summary: list, example: dict, quality: dict) -> list:
    """Список строк для листа «Описание»."""
    lines = []
    add = lines.append

    tgt = list(config.TARGET_STORES)
    per_store = meta["per_store"]
    n_rows = meta["n_rows"]
    date_min, date_max = meta["date_min"], meta["date_max"]
    span_days = max((date_max - date_min).days, 1)
    weeks = round(span_days / 7)

    # --- заголовок ---
    add("АВТОМАТИЗАЦИЯ: РАСЧЁТ ПЕРИОДОВ ОЧЕРЕДИ НА КАССАХ. Александра Сарычева.")
    add("Пайплайн Python (pandas) + живой Excel. Запуск: python main.py")
    add("")

    # --- 1. Исходные данные ---
    add("1. ИСХОДНЫЕ ДАННЫЕ")
    add(f"{config.STORES_FILE} — {_num(meta['n_stores_ref'])} строк: store_id, store_uuid (справочник магазинов).")
    add(
        f"{config.CHECKS_FILE} — {_num(meta['n_checks_all'])} строк: checks_number, store_uuid, "
        "employees_id, quantity, selling_price, checkout_id1, start_operation_dt, end_operation_dt "
        "(чек: начало и окончание операции на кассе)."
    )
    add("Ключ связи — store_uuid: в таблице чеков нет store_id, поэтому магазин подтягивается только через uuid.")
    stores_txt = " и ".join(
        f"{s} ({_num(per_store.get(s, 0))} {_plural(int(per_store.get(s, 0)), ('чек', 'чека', 'чеков'))})"
        for s in tgt
    )
    add(
        f"Период данных: {date_min.strftime('%d.%m.%Y')}–{date_max.strftime('%d.%m.%Y')}. "
        f"Целевые магазины: {stores_txt} — итого {_num(n_rows)} чек."
    )
    add("")

    # --- 2. Шаг 1: загрузка и склейка ---
    add("2. ШАГ 1. ЗАГРУЗКА И СКЛЕЙКА (ingest.py, лист «Данные»)")
    add("2.1. Чтение обоих CSV в pandas (UTF-8, разделитель — запятая, BOM отбрасывается).")
    add("2.2. Внутреннее соединение checks[store_uuid] → stores[store_uuid] + фильтр по целевым store_id.")
    add(
        "2.3. Типы: даты → datetime по формату %d.%m.%Y %H:%M:%S, checkout_id1 → текст "
        "(алиас checkout_id, как в задании), числа → int."
    )
    add("2.4. Ровно 8 полей задания в заданном порядке, сортировка ORDER BY store_id, start_operation_dt.")
    add(
        f"Итог: {_num(n_rows)} строк; поля: checks_number, store_id, employees_id, quantity, "
        "selling_price, checkout_id, start_operation_dt, end_operation_dt."
    )
    add("")

    # --- 3. Шаг 2: SQL ---
    add("3. ШАГ 2. ТО ЖЕ САМОЕ В SQL (лист «SQL»)")
    add(
        "INNER JOIN по store_uuid + WHERE ss.store_id IN (98451680, 12864064) + алиас "
        "checkout_id1 AS checkout_id. Полный текст запроса — на листе «SQL» "
        "(основной запрос + расширение с оконными функциями для периодов)."
    )
    add("")

    # --- 4. Шаг 3: алгоритм ---
    add("4. ШАГ 3. РАСЧЁТ ПЕРИОДОВ ОЧЕРЕДИ (engine.py, лист «Очередь»)")
    add("4.1. Определение: очередь = все кассы магазина, работавшие в день, заняты одновременно.")
    add(
        f"4.2. Валидация: пересечений интервалов на одной кассе — "
        f"{_num(quality['same_till_overlaps'])}; агрегаты не склеивались."
    )
    add(
        "4.3. Алгоритм: чек → два события (+1 на начало, −1 на конец); сортировка по времени, "
        "на одной секунде конец идёт перед началом; бегущая сумма = число занятых касс."
    )
    add(
        "4.4. Порог = открытые кассы в день (кассы с хотя бы одним чеком за день); "
        "период очереди = интервал, где число занятых касс ≥ открытых."
    )
    add(
        "4.5. Конец периода фиксируется на событии-выхода кассы; смежные периоды "
        "(следующий начинается не позже, чем закончился предыдущий) склеиваются в один."
    )
    add(
        "4.6. Реализация: Python/pandas — события, бегущая сумма, склейка. Живые формулы "
        "оставлены на листах «Очередь» (F:G), «Сводка» и «Пример» — не значениями."
    )
    add("")

    # --- 5. Результат ---
    add("5. РЕЗУЛЬТАТ")
    for row in summary:
        s = row["store_id"]
        n = row["n_periods"]
        add(
            f"Магазин {s}: {n} {_plural(n, ('период', 'периода', 'периодов'))} очереди, "
            f"суммарно {_sec(row['total_sec'])} секунд, максимум {_sec(row['max_sec'])} секунд "
            f"({_d(row['max_start'])}–{_d(row['max_end'])})."
        )
    total_n = sum(r["n_periods"] for r in summary)
    total_sec = sum(r["total_sec"] for r in summary)
    max_sec = max(r["max_sec"] for r in summary)
    med_daily = int(round(quality["median_daily"]))
    max_open = max((r["n_periods"] for r in summary), default=0)
    peak_open = max(
        (quality["tills_per_store"].get(r["store_id"], 0) for r in summary), default=0
    )
    add(
        f"Итого: {total_n} {_plural(total_n, ('период', 'периода', 'периодов'))} за {weeks} "
        f"{_plural(weeks, ('неделю', 'недели', 'недель'))}, {_sec(total_sec)} секунд "
        f"({_min_total(total_sec)} минуты), максимум {_sec(max_sec)} секунд."
    )
    add(
        f"Вывод: очереди кратковременны — медианный день даёт ~{_num(med_daily)} чеков, "
        f"открытых касс в магазине до {peak_open}; одновременная занятость всех касс "
        "случается лишь на единицы секунд."
    )
    add(
        "Лист «Сводка» пересчитывает те же цифры живыми формулами "
        "(COUNTIFS, SUMPRODUCT/MAX) поверх листа «Очередь»."
    )
    add("")

    # --- 6. День-пример ---
    add("6. ПРОВЕРКА ЛОГИКИ НА ОДНОМ ДНЕ (лист «Пример»)")
    ex_day = dt.date.fromisoformat(config.EXAMPLE_DAY)
    if example.get("n_checks"):
        n = example["n_checks"]
        flags = example["n_flags"]
        dist = example["n_distinct_starts"]
        per = example["n_periods_in_day"]
        same_ts = ""
        if flags > dist:
            # два чека стартовали в одну секунду
            vc = example["flagged_starts"].value_counts()
            dup_ts = vc[vc > 1].index[0]
            same_ts = f" (два чека стартуют в {dup_ts.strftime('%H:%M:%S')} одновременно)"
        add(
            f"{ex_day.strftime('%d.%m.%Y')}, магазин {config.EXAMPLE_STORE} — {_num(n)} "
            f"{_plural(n, ('чек', 'чека', 'чеков'))}."
        )
        add(
            "Живые формулы: сколько касс занято на момент начала чека (SUMPRODUCT по интервалам), "
            "сколько касс открыто в день (уникальные checkout_id), флаг «ЕСТЬ ОЧЕРЕДЬ»."
        )
        add(
            f"Флаг стоит на {flags} строках{same_ts} — это ровно те же {per} "
            f"{_plural(per, ('период', 'периода', 'периодов'))} за этот день, что и расчёт "
            f"движком ({dist} уникальных моментов старта); открытых касс в день — "
            f"{example['open_tills']}. Методику видно построчно."
        )
    else:
        add(f"{ex_day.strftime('%d.%m.%Y')}: чеков нет — лист «Пример» пуст.")
    add("")

    # --- 7. Допущения и качество ---
    add("7. ДОПУЩЕНИЯ И КАЧЕСТВО ДАННЫХ")
    add("• «Открытая касса» = касса с хотя бы одним чеком за день (в данных нет смен/графиков).")
    low = quality["low_days"]
    if len(low):
        add(
            f"• {_day_range(low)} — неполные данные против ~{_num(quality['median_daily'])} "
            "чеков в обычный день; периодов очереди там нет, данные оставлены как есть."
        )
    add(
        f"• Длительности чеков: от {_sec(quality['dur_min'])} до {_sec(quality['dur_max'])} "
        f"секунд, медиана {_sec(quality['dur_median'])} секунд; даты без распознавания — "
        f"{_num(meta['n_bad_dates'])}. Выбросы оставлены как есть."
    )
    add("")

    # --- 8. Обновление ---
    add("8. КАК ОБНОВИТЬ РЕШЕНИЕ")
    add(
        "Положите свежие CSV в папку данных (config.DATA_DIR) и запустите python main.py — "
        "отчёт (все 6 листов) пересоберётся; листы «Сводка» и «Пример» пересчитаются "
        "формулами Excel при открытии. Параметры (целевые магазины, день-пример) — в config.py."
    )
    return lines

# ==================== report.py ====================
# -*- coding: utf-8 -*-
"""Сборка Excel-отчёта через openpyxl: 6 листов, тяжёлая логика — значениями,
сводки и проверки — живыми формулами Excel (без COM, без Excel на машине).

Листы: Описание | SQL | Данные | Очередь | Сводка | Пример
"""
import math
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


HEADER_FONT = Font(bold=True)
HEADER_FILL = PatternFill("solid", fgColor="D9D9D9")
HEAD_FILL = PatternFill("solid", fgColor="FFC7CE")  # «ЕСТЬ ОЧЕРЕДЬ»
HEAD_FONT = Font(bold=True, color="1F4E79")
RED_FILL = PatternFill("solid", bgColor="FFC7CE")
DT_FMT = config.EXCEL_DT_FORMAT

CHARS_PER_LINE = 110  # примерная ширина строки текста при ширине колонки 120


def _autosize_text(ws, lines, heading_re=None):
    """Пишет строки в колонку A, заголовки — жирным, высота под перенос."""
    for line in lines:
        ws.append([line])
        cell = ws.cell(row=ws.max_row, column=1)
        if not line:
            continue
        if (heading_re and heading_re(line)) or ws.max_row == 1:
            cell.font = HEAD_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        n_lines = max(1, math.ceil(len(line) / CHARS_PER_LINE))
        ws.row_dimensions[ws.max_row].height = 15 * n_lines
    ws.column_dimensions["A"].width = 120


def _header(ws, headers, widths=None):
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
    ws.freeze_panes = "A2"
    if widths:
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w


def _is_heading(line: str) -> bool:
    import re

    return bool(re.match(r"^\d+\.\s", line))


def build_report(
    out_path: Path,
    checks,
    periods,
    summary,
    example,
    desc_lines,
    sql_text: str,
) -> Path:
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    wb.calculation.fullCalcOnLoad = True  # Excel пересчитает формулы при открытии

    # ---------- 1. Описание ----------
    ws = wb.active
    ws.title = "Описание"
    _autosize_text(ws, desc_lines, heading_re=_is_heading)

    # ---------- 2. SQL ----------
    ws = wb.create_sheet("SQL")
    _autosize_text(ws, sql_text.splitlines(), heading_re=lambda l: l.startswith("-- "))

    # ---------- 3. Данные ----------
    ws = wb.create_sheet("Данные")
    cols = [
        "checks_number",
        "store_id",
        "employees_id",
        "quantity",
        "selling_price",
        "checkout_id",
        "start_operation_dt",
        "end_operation_dt",
    ]
    _header(
        ws,
        cols,
        widths=[14, 12, 13, 10, 14, 12, 20, 20],
    )
    for row in checks[cols].itertuples(index=False, name=None):
        ws.append(list(row))
    # формат дат у двух колонок (G, H)
    for row in ws.iter_rows(min_row=2, min_col=7, max_col=8):
        for cell in row:
            cell.number_format = DT_FMT

    # ---------- 4. Очередь ----------
    ws = wb.create_sheet("Очередь")
    _header(
        ws,
        [
            "store_id",
            "queue_start",
            "queue_end",
            "open_tills",
            "peak_busy",
            "Длительность_сек",
            "Длительность_мин",
        ],
        widths=[12, 20, 20, 12, 11, 17, 17],
    )
    for r in periods.itertuples(index=False, name=None):
        # r = store_id, queue_start, queue_end, open_tills, peak_busy, sec
        ws.append([r[0], r[1], r[2], r[3], r[4], None, None])
        i = ws.max_row
        ws.cell(row=i, column=6).value = f"=(C{i}-B{i})*86400"
        ws.cell(row=i, column=6).number_format = "0"
        ws.cell(row=i, column=7).value = f"=ROUND(F{i}/60,1)"
        ws.cell(row=i, column=2).number_format = DT_FMT
        ws.cell(row=i, column=3).number_format = DT_FMT

    # ---------- 5. Сводка ----------
    ws = wb.create_sheet("Сводка")
    _header(
        ws,
        ["Магазин", "Периодов очереди", "Общее время, сек", "Общее время, мин", "Макс. период, сек"],
        widths=[12, 19, 19, 19, 20],
    )
    n_p = len(periods)
    p_last = max(n_p + 1, 2)  # диапазон строк листа Очередь
    for row in summary:
        ws.append([row["store_id"], None, None, None, None])
        i = ws.max_row
        a = f"Очередь!$A$2:$A${p_last}"
        f = f"Очередь!$F$2:$F${p_last}"
        ws.cell(row=i, column=2).value = f"=COUNTIFS({a},A{i})"
        ws.cell(row=i, column=3).value = f"=SUMPRODUCT(({a}=A{i})*{f})"
        ws.cell(row=i, column=4).value = f"=ROUND(C{i}/60,1)"
        ws.cell(row=i, column=5).value = f"=SUMPRODUCT(MAX(({a}=A{i})*{f}))"
    # Итого
    ws.append(["Итого", None, None, None, None])
    t = ws.max_row
    first, last = 2, t - 1
    ws.cell(row=t, column=2).value = f"=SUM(B{first}:B{last})"
    ws.cell(row=t, column=3).value = f"=SUM(C{first}:C{last})"
    ws.cell(row=t, column=4).value = f"=ROUND(C{t}/60,1)"
    ws.cell(row=t, column=5).value = f"=MAX(E{first}:E{last})"
    for c in range(1, 6):
        ws.cell(row=t, column=c).font = HEADER_FONT
        ws.cell(row=t, column=c).fill = HEADER_FILL

    # ---------- 6. Пример ----------
    ws = wb.create_sheet("Пример")
    _header(
        ws,
        cols
        + ["Занято_касс_на_начало", "Касс_открыто_в_день", "Очередь_на_момент_чека"],
        widths=[14, 12, 13, 10, 14, 12, 20, 20, 23, 21, 24],
    )
    for row in example[cols].itertuples(index=False, name=None):
        ws.append(list(row) + [None, None, None])
        i = ws.max_row
        last_row_placeholder = None  # диапазон заполним после всех строк
        ws.cell(row=i, column=7).number_format = DT_FMT
        ws.cell(row=i, column=8).number_format = DT_FMT

    n_ex = ws.max_row  # включая заголовок
    b_rng = f"$B$2:$B${n_ex}"
    g_rng = f"$G$2:$G${n_ex}"
    h_rng = f"$H$2:$H${n_ex}"
    f_rng = f"$F$2:$F${n_ex}"
    for i in range(2, n_ex + 1):
        ws.cell(row=i, column=9).value = (
            f"=SUMPRODUCT(({b_rng}=$B{i})*({g_rng}<=$G{i})*({h_rng}>$G{i}))"
        )
        ws.cell(row=i, column=10).value = (
            f"=ROUND(SUMPRODUCT(({f_rng}<>\"\")/COUNTIF({f_rng},{f_rng}&\"\")),0)"
        )
        ws.cell(row=i, column=11).value = f'=IF(I{i}>=J{i},"ЕСТЬ ОЧЕРЕДЬ","нет")'
    if n_ex >= 2:
        ws.conditional_formatting.add(
            f"K2:K{n_ex}",
            CellIsRule(operator="equal", formula=['"ЕСТЬ ОЧЕРЕДЬ"'], fill=RED_FILL),
        )

    wb.save(out_path)
    return out_path

# ==================== validate.py ====================
# -*- coding: utf-8 -*-
"""Валидация пайплайна против эталона тестового задания «Спутник».

Эталон (tests/fixtures/queue_periods_ref.csv):
    23 периода (98451680: 3/30 c/макс 16 c; 12864064: 20/306 c/макс 47 c),
    день 04.12.2024 магазина 12864064: 897 чеков, 5 открытых касс,
    7 флагов = 6 периодов, данные: 50 581 строка (24 194 + 26 387).

Проверяет и расчёт (pandas), и структуру Excel (живые формулы на месте).
Запуск: python validate.py  ->  validate_report.txt + код возврата.
"""
import io
import sys
from pathlib import Path


FIXTURE_CSV = """\
store_id,q_start,q_end,open_tills,peak_busy,sec
12864064,2024-12-04 12:01:26,2024-12-04 12:01:38,5,5,12.0
12864064,2024-12-04 12:34:48,2024-12-04 12:35:31,5,5,43.0
12864064,2024-12-04 17:07:19,2024-12-04 17:07:26,5,5,7.0
12864064,2024-12-04 17:08:32,2024-12-04 17:08:36,5,5,4.0
12864064,2024-12-04 17:31:05,2024-12-04 17:31:24,5,5,19.0
12864064,2024-12-04 17:32:42,2024-12-04 17:33:29,5,5,47.0
12864064,2024-12-09 19:07:52,2024-12-09 19:07:55,5,5,3.0
12864064,2024-12-09 19:08:01,2024-12-09 19:08:06,5,5,5.0
12864064,2024-12-15 11:44:01,2024-12-15 11:44:28,5,5,27.0
12864064,2024-12-15 14:13:10,2024-12-15 14:13:34,5,5,24.0
12864064,2024-12-15 14:18:45,2024-12-15 14:19:15,5,5,30.0
12864064,2024-12-16 20:39:58,2024-12-16 20:40:06,5,5,8.0
12864064,2024-12-16 20:41:11,2024-12-16 20:41:15,5,5,4.0
12864064,2024-12-16 20:42:44,2024-12-16 20:43:07,5,5,23.0
12864064,2024-12-19 17:50:28,2024-12-19 17:50:46,5,5,18.0
12864064,2024-12-19 17:50:54,2024-12-19 17:51:01,5,5,7.0
12864064,2024-12-19 17:51:09,2024-12-19 17:51:13,5,5,4.0
12864064,2024-12-20 17:43:11,2024-12-20 17:43:14,5,5,3.0
12864064,2024-12-26 13:18:01,2024-12-26 13:18:12,5,5,11.0
12864064,2024-12-26 18:18:33,2024-12-26 18:18:40,5,5,7.0
98451680,2024-12-03 20:07:46,2024-12-03 20:07:57,5,5,11.0
98451680,2024-12-03 20:08:20,2024-12-03 20:08:36,5,5,16.0
98451680,2024-12-03 20:08:37,2024-12-03 20:08:40,5,5,3.0
"""

# Эталонные числа тестового задания
EXP_ROWS = 50581
EXP_PER_STORE = {98451680: 24194, 12864064: 26387}
EXP_SUMMARY = {98451680: (3, 30.0, 16.0), 12864064: (20, 306.0, 47.0)}
EXP_TOTAL = (23, 336.0, 47.0)
EXP_EXAMPLE = {"n_checks": 897, "open_tills": 5, "n_flags": 7,
               "n_distinct_starts": 6, "n_periods_in_day": 6}


def _close(a, b, tol=1e-6) -> bool:
    try:
        return abs(float(a) - float(b)) <= tol
    except (TypeError, ValueError):
        return a == b


class Checker:
    def __init__(self):
        self.lines = []
        self.failed = 0

    def check(self, name, actual, expected, tol=None):
        if tol is None:
            ok = actual == expected
        else:
            ok = _close(actual, expected, tol)
        mark = "PASS" if ok else "FAIL"
        if not ok:
            self.failed += 1
        self.lines.append(f"[{mark}] {name}: ожидалось={expected!r} получено={actual!r}")
        return ok

    def write(self, path: Path):
        path.write_text("\n".join(self.lines) + "\n", encoding="utf-8")


def run_validation(out_path: Path = None, data_dir: Path = None) -> bool:
    import pandas as pd


    out_path = Path(out_path or config.OUTPUT_DIR / config.OUTPUT_NAME)
    c = Checker()

    # ---------- 1. Расчёт ----------
    ds = load_dataset(data_dir or config.DATA_DIR)
    meta, checks = ds["meta"], ds["checks"]
    c.check("Данные: строк", meta["n_rows"], EXP_ROWS)
    for s, exp in EXP_PER_STORE.items():
        c.check(f"Данные: чеков магазина {s}", meta["per_store"].get(s), exp)
    c.check("Данные: битых дат", meta["n_bad_dates"], 0)

    periods = compute_periods(checks)
    c.check("Очередь: периодов всего", len(periods), EXP_TOTAL[0])

    summary = summarize(periods, config.TARGET_STORES)
    for row in summary:
        exp_n, exp_tot, exp_max = EXP_SUMMARY[row["store_id"]]
        c.check(f"Сводка {row['store_id']}: периодов", row["n_periods"], exp_n)
        c.check(f"Сводка {row['store_id']}: сумма сек", row["total_sec"], exp_tot, tol=1e-6)
        c.check(f"Сводка {row['store_id']}: макс сек", row["max_sec"], exp_max, tol=1e-6)
    c.check("Сводка: всего периодов", sum(r["n_periods"] for r in summary), EXP_TOTAL[0])
    c.check("Сводка: всего секунд", sum(r["total_sec"] for r in summary), EXP_TOTAL[1], tol=1e-6)
    c.check("Сводка: макс секунд", max(r["max_sec"] for r in summary), EXP_TOTAL[2], tol=1e-6)

    # ---------- 2. Периоды против эталонного CSV ----------
    if FIXTURE_CSV:
        ref = pd.read_csv(io.StringIO(FIXTURE_CSV), parse_dates=["q_start", "q_end"])
        got = periods.rename(columns={"queue_start": "q_start", "queue_end": "q_end"})
        cols = ["store_id", "q_start", "q_end", "open_tills", "peak_busy", "sec"]
        a = ref[cols].sort_values(cols[:3]).reset_index(drop=True)
        b = got[cols].sort_values(cols[:3]).reset_index(drop=True)
        c.check("Периоды: строк как в эталоне", len(b), len(a))
        same = len(a) == len(b)
        if same:
            for col in cols:
                if col in ("q_start", "q_end"):
                    eq = (a[col] == b[col]).all()
                elif col == "sec":
                    eq = (a[col].sub(b[col]).abs() <= 1e-6).all()
                else:
                    eq = (a[col] == b[col]).all()
                if not eq:
                    same = False
                    diff = a[~(a[col] == b[col])] if col != "sec" else a[a[col].sub(b[col]).abs() > 1e-6]
                    c.lines.append(f"[FAIL] Периоды: колонка {col} расходится, строки эталона:\n"
                                   + diff.to_string())
                    c.failed += 1
                    break
        if same:
            c.lines.append("[PASS] Периоды: полное совпадение с эталоном (все колонки, все строки)")
    else:
        c.lines.append(f"[FAIL] нет фикстуры")
        c.failed += 1

    # ---------- 3. День-пример ----------
    example = example_stats(checks, periods, config.EXAMPLE_STORE, config.EXAMPLE_DAY)
    for key, exp in EXP_EXAMPLE.items():
        c.check(f"Пример: {key}", example.get(key), exp)

    # ---------- 4. Структура Excel (живые формулы) ----------
    if out_path.exists():
        from openpyxl import load_workbook

        wb = load_workbook(out_path)
        c.check("Excel: листы", wb.sheetnames,
                ["Описание", "SQL", "Данные", "Очередь", "Сводка", "Пример"])
        c.check("Excel: Данные строк (с заголовком)", wb["Данные"].max_row, EXP_ROWS + 1)
        c.check("Excel: Очередь строк", wb["Очередь"].max_row, EXP_TOTAL[0] + 1)
        c.check("Excel: Пример строк", wb["Пример"].max_row, EXP_EXAMPLE["n_checks"] + 1)
        c.check("Excel: формула F2 на «Очередь»",
                str(wb["Очередь"]["F2"].value), "=(C2-B2)*86400")
        c.check("Excel: формула B2 на «Сводка»",
                str(wb["Сводка"]["B2"].value).startswith("="), True)
        c.check("Excel: формула K2 на «Пример»",
                str(wb["Пример"]["K2"].value).startswith("=IF("), True)
        c.check("Excel: пересчёт при открытии", wb.calculation.fullCalcOnLoad, True)
        c.check("Excel: формат даты B2 «Очередь»",
                wb["Очередь"]["B2"].number_format, config.EXCEL_DT_FORMAT)
    else:
        c.lines.append(f"[FAIL] нет файла отчёта {out_path}")
        c.failed += 1

    report_path = out_path.parent / "validate_report.txt" if out_path.parent else Path("validate_report.txt")
    c.write(report_path)
    ok = c.failed == 0
    print(f"Валидация: {'ВСЕ ПРОВЕРКИ ПРОЙДЕНЫ' if ok else f'ОШИБОК: {c.failed}'} "
          f"(отчёт: {report_path})")
    for line in c.lines:
        if line.startswith("[FAIL]"):
            print(line)
    return ok



# ==================== templates/sql.txt ====================
SQL_TEXT = """\
-- Тестовое задание «Спутник» / ведущий аналитик. Александра Сарычева.
-- Логика объединения и выборки, воспроизведённая в Power Query (лист «Данные»).
-- Имена таблиц = имена файлов, имена полей = имена столбцов.
-- Префиксы: scq = store_checkout_queues, ss = store_stores.
-- Примечание: в файле store_checkout_queues столбец кассы назван checkout_id1,
-- а в итоговой таблице по заданию поле называется checkout_id — поэтому алиас.

SELECT
    scq.checks_number,
    ss.store_id,
    scq.employees_id,
    scq.quantity,
    scq.selling_price,
    scq.checkout_id1        AS checkout_id,
    scq.start_operation_dt,
    scq.end_operation_dt
FROM store_checkout_queues AS scq
INNER JOIN store_stores AS ss
        ON scq.store_uuid = ss.store_uuid
WHERE ss.store_id IN (98451680, 12864064)
ORDER BY ss.store_id, scq.start_operation_dt;

-- =====================================================================
-- ДОПОЛНИТЕЛЬНО (не требовалось заданием, но по сути задачи):
-- периоды, когда на кассах есть очередь.
-- Определение: очередь = все кассы магазина, работавшие в этот день,
-- заняты одновременно (новый покупатель вынужден ждать).
-- Алгоритм: разворот чеков в события (начало +1 / конец -1),
-- бегущая сумма = число занятых касс в каждый момент, порог = число
-- открытых касс в день. Диалект — PostgreSQL.
-- =====================================================================

WITH ev AS (
    SELECT ss.store_id,
           scq.checkout_id1,
           scq.start_operation_dt AS ts,
           1                      AS delta
    FROM store_checkout_queues AS scq
    INNER JOIN store_stores AS ss ON scq.store_uuid = ss.store_uuid
    WHERE ss.store_id IN (98451680, 12864064)

    UNION ALL

    SELECT ss.store_id,
           scq.checkout_id1,
           scq.end_operation_dt,
           -1
    FROM store_checkout_queues AS scq
    INNER JOIN store_stores AS ss ON scq.store_uuid = ss.store_uuid
    WHERE ss.store_id IN (98451680, 12864064)
),
daily_open AS (                       -- открытые кассы в день
    SELECT store_id,
           CAST(ts AS DATE)           AS d,
           COUNT(DISTINCT checkout_id1) AS open_tills
    FROM ev
    WHERE delta = 1
    GROUP BY store_id, CAST(ts AS DATE)
),
running AS (                          -- бегущая сумма: занято касс в момент ts
    SELECT store_id,
           ts,
           SUM(delta) OVER (PARTITION BY store_id
                            ORDER BY ts, delta
                            ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW) AS busy_tills
    FROM ev
),
state AS (
    SELECT r.store_id,
           r.ts,
           r.busy_tills,
           o.open_tills,
           CASE WHEN r.busy_tills >= o.open_tills THEN 1 ELSE 0 END AS in_queue
    FROM running AS r
    JOIN daily_open AS o
      ON o.store_id = r.store_id
     AND o.d = CAST(r.ts AS DATE)
),
islands AS (                          -- группируем подряд идущие события с одинаковым флагом
    SELECT store_id,
           ts,
           in_queue,
           ts - make_interval(secs => ROW_NUMBER() OVER (PARTITION BY store_id, in_queue
                                                          ORDER BY ts)) AS grp
    FROM state
)
SELECT store_id,
       MIN(ts) AS queue_start,
       MAX(ts) AS queue_end,
       MAX(ts) - MIN(ts) AS queue_duration
FROM islands
WHERE in_queue = 1
GROUP BY store_id, grp
ORDER BY store_id, queue_start;
"""


# ==================== main.py ====================
# -*- coding: utf-8 -*-
"""Точка входа: CSV -> расчёт -> живой Excel-отчёт.

Запуск:
    python main.py                 # собрать отчёт в output/queue_report.xlsx
    python main.py --validate      # + сверка с эталоном тестового задания
    python main.py --data-dir D --out file.xlsx --targets 98451680 12864064
"""
import argparse
import sys
import time
from pathlib import Path



def parse_args(argv=None):
    p = argparse.ArgumentParser(description="Пайплайн: периоды очереди на кассах -> живой Excel")
    p.add_argument("--data-dir", type=Path, default=config.DATA_DIR, help="папка с CSV")
    p.add_argument("--out", type=Path, default=None, help="путь к итоговому xlsx")
    p.add_argument("--targets", type=int, nargs="+", default=config.TARGET_STORES,
                   help="целевые store_id")
    p.add_argument("--example-store", type=int, default=config.EXAMPLE_STORE)
    p.add_argument("--example-day", default=config.EXAMPLE_DAY, help="yyyy-mm-dd")
    p.add_argument("--validate", action="store_true", help="после сборки запустить сверку с эталоном")
    return p.parse_args(argv)


def run(args) -> Path:
    import datetime as dt


    t0 = time.time()
    # конфигурация переопределяется аргументами (config как источник истины для текста)
    config.TARGET_STORES = list(args.targets)
    config.EXAMPLE_STORE = int(args.example_store)
    config.EXAMPLE_DAY = str(args.example_day)

    print(f"[1/4] Читаю CSV из {args.data_dir} ...")
    ds = load_dataset(args.data_dir, args.targets)
    meta = ds["meta"]
    checks = ds["checks"]
    print(f"      {meta['n_rows']} строк целевых магазинов "
          f"(всего в файле: {meta['n_checks_all']})")

    print("[2/4] Считаю периоды очереди ...")
    periods = compute_periods(checks)
    summary = summarize(periods, args.targets)
    example = example_stats(checks, periods, args.example_store, args.example_day)
    quality = data_quality(checks)
    # таблица чеков дня-примера для листа «Пример»
    import pandas as pd

    day = pd.Timestamp(args.example_day).date()
    example_df = checks[
        (checks["store_id"] == args.example_store)
        & (checks["start_operation_dt"].dt.date == day)
    ].copy()
    print(f"      периодов: {len(periods)}, "
          + ", ".join(f"{r['store_id']}: {r['n_periods']}" for r in summary))

    print("[3/4] Генерирую текст описания и читаю SQL ...")
    desc_lines = build_description(meta, summary, example, quality)
    sql_text = SQL_TEXT

    print("[4/4] Собираю Excel (openpyxl, живые формулы) ...")
    out = args.out or (config.OUTPUT_DIR / config.OUTPUT_NAME)
    build_report(out, checks, periods, summary, example_df, desc_lines, sql_text)
    print(f"      готово за {time.time() - t0:.1f} с: {out}")
    return Path(out)


def main(argv=None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    args = parse_args(argv)
    out = run(args)
    if args.validate:

        ok = run_validation(out_path=out, data_dir=args.data_dir)
        return 0 if ok else 1
    print(f"Отчёт: {out}")
    print("Запуск с --validate — сверка с эталоном тестового задания.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
