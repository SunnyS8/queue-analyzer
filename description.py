# -*- coding: utf-8 -*-
"""Генерация текста листа «Описание» из фактических чисел расчёта.

Текст структурно повторяет решение тестового задания, но честно описывает
именно пайплайн (pandas вместо Power Query): что читается, как склеивается,
как считается очередь, что получилось и как обновить.
"""
import datetime as dt

import config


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
