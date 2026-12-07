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
