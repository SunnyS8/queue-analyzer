# -*- coding: utf-8 -*-
"""Синтетические тесты движка очередей (без pytest — просто python tests/test_engine.py).

Проверяют саму логику: порог по открытым кассам, порядок «конец перед началом»
на одной секунде, склейку смежных периодов, флаги дня-примера.
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import pandas as pd

import engine

T0 = pd.Timestamp("2024-12-01 10:00:00")


def _mk(rows):
    """rows = (checkout, offset_start_sec, offset_end_sec) -> checks DataFrame."""
    data = []
    for i, (cid, s, e) in enumerate(rows):
        data.append(
            {
                "checks_number": 1000 + i,
                "store_id": 1,
                "employees_id": 10,
                "quantity": 1,
                "selling_price": 100,
                "checkout_id": str(cid),
                "start_operation_dt": T0 + pd.Timedelta(seconds=s),
                "end_operation_dt": T0 + pd.Timedelta(seconds=e),
            }
        )
    return pd.DataFrame(data)


def _fmt(periods):
    return [
        ((r.queue_start - T0).total_seconds(), (r.queue_end - T0).total_seconds(), r.sec)
        for r in periods.itertuples()
    ]


def test_no_queue_when_tills_free():
    # 2 кассы работают, но никогда не заняты одновременно — очереди нет
    # (смены подобраны так, что на любой момент занята максимум одна касса)
    checks = _mk([(1, 0, 10), (1, 20, 30), (2, 10, 15), (2, 30, 35)])
    p = engine.compute_periods(checks)
    assert len(p) == 0, f"ожидалось 0 периодов, получено {len(p)}"


def test_basic_queue_all_tills_busy():
    # 3 кассы заняты с 0 по 10 секунду -> период 0..10
    checks = _mk([(1, 0, 10), (2, 0, 10), (3, 0, 20)])
    p = engine.compute_periods(checks)
    assert _fmt(p) == [(0, 10, 10.0)], _fmt(p)
    assert p.iloc[0]["open_tills"] == 3


def test_end_before_start_same_second():
    # касса 1 закрывает чек в 10-ю секунду и тут же открывает новый:
    # конец идёт перед началом -> период закрывается и открывается в одной
    # точке, склейка даёт один период 0..20
    checks = _mk([(1, 0, 10), (1, 10, 20), (2, 0, 20), (3, 0, 20)])
    p = engine.compute_periods(checks)
    assert _fmt(p) == [(0, 20, 20.0)], f"склейка не сработала: {_fmt(p)}"


def test_two_periods_with_gap():
    # очередь 0..10, затем все кассы свободны, затем снова 20..30 — два периода
    checks = _mk([(1, 0, 10), (2, 0, 40), (3, 0, 10), (1, 20, 30), (3, 20, 30)])
    p = engine.compute_periods(checks)
    assert _fmt(p) == [(0, 10, 10.0), (20, 30, 10.0)], _fmt(p)


def test_threshold_is_open_tills_not_total():
    # касс 4, но четвёртая сегодня не работала -> порог 3, не 4
    checks = _mk([(1, 0, 10), (2, 0, 10), (3, 0, 10)])
    p = engine.compute_periods(checks)
    assert len(p) == 1 and p.iloc[0]["open_tills"] == 3


def test_example_flags():
    # день-пример: 3 кассы, все заняты в 0..10; чек в 5-ю секунду видит очередь
    checks = _mk([(1, 0, 10), (2, 0, 10), (3, 0, 10), (1, 5, 15)])
    # в 5-ю секунду: заняты кассы 1,2,3 (касса1 ещё не освободилась: end=10 > 5)
    # плюс сам новый чек -> I=4 >= J=3? считает engine:
    st = engine.example_stats(checks, engine.compute_periods(checks), store=1,
                              day="2024-12-01")
    assert st["n_checks"] == 4, st
    assert st["open_tills"] == 3, st
    # флаги: все4 чека видят >=3 занятых на своём старте
    assert st["n_flags"] == 4, st
    assert st["n_periods_in_day"] >= 1, st


def test_summary_and_quality():
    checks = _mk([(1, 0, 10), (2, 0, 10), (3, 0, 20)])
    p = engine.compute_periods(checks)
    s = engine.summarize(p, [1, 999])
    assert s[0]["n_periods"] == 1 and s[0]["total_sec"] == 10.0
    assert s[1]["n_periods"] == 0 and s[1]["total_sec"] == 0.0
    q = engine.data_quality(checks)
    assert q["same_till_overlaps"] == 0
    assert q["dur_min"] == 10.0 and q["dur_max"] == 20.0


def main():
    tests = [v for k, v in sorted(globals().items()) if k.startswith("test_")]
    failed = 0
    for t in tests:
        try:
            t()
            print(f"  ok   {t.__name__}")
        except AssertionError as exc:
            failed += 1
            print(f"  FAIL {t.__name__}: {exc}")
    print(f"Тесты: {len(tests) - failed}/{len(tests)} прошли")
    return failed == 0


if __name__ == "__main__":
    sys.exit(0 if main() else 1)
