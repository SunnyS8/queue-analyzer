# -*- coding: utf-8 -*-
"""Валидация пайплайна против эталона тестового задания «Спутник».

Эталон (tests/fixtures/queue_periods_ref.csv):
    23 периода (98451680: 3/30 c/макс 16 c; 12864064: 20/306 c/макс 47 c),
    день 04.12.2024 магазина 12864064: 897 чеков, 5 открытых касс,
    7 флагов = 6 периодов, данные: 50 581 строка (24 194 + 26 387).

Проверяет и расчёт (pandas), и структуру Excel (живые формулы на месте).
Запуск: python validate.py  ->  validate_report.txt + код возврата.
"""
import sys
from pathlib import Path

import config

FIXTURE = Path(__file__).parent / "tests" / "fixtures" / "queue_periods_ref.csv"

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


def run(out_path: Path = None, data_dir: Path = None) -> bool:
    import pandas as pd

    import description  # noqa: F401  (проверка импортируемости)
    import engine
    import ingest
    import report  # noqa: F401

    out_path = Path(out_path or config.OUTPUT_DIR / config.OUTPUT_NAME)
    c = Checker()

    # ---------- 1. Расчёт ----------
    ds = ingest.load_dataset(data_dir or config.DATA_DIR)
    meta, checks = ds["meta"], ds["checks"]
    c.check("Данные: строк", meta["n_rows"], EXP_ROWS)
    for s, exp in EXP_PER_STORE.items():
        c.check(f"Данные: чеков магазина {s}", meta["per_store"].get(s), exp)
    c.check("Данные: битых дат", meta["n_bad_dates"], 0)

    periods = engine.compute_periods(checks)
    c.check("Очередь: периодов всего", len(periods), EXP_TOTAL[0])

    summary = engine.summarize(periods, config.TARGET_STORES)
    for row in summary:
        exp_n, exp_tot, exp_max = EXP_SUMMARY[row["store_id"]]
        c.check(f"Сводка {row['store_id']}: периодов", row["n_periods"], exp_n)
        c.check(f"Сводка {row['store_id']}: сумма сек", row["total_sec"], exp_tot, tol=1e-6)
        c.check(f"Сводка {row['store_id']}: макс сек", row["max_sec"], exp_max, tol=1e-6)
    c.check("Сводка: всего периодов", sum(r["n_periods"] for r in summary), EXP_TOTAL[0])
    c.check("Сводка: всего секунд", sum(r["total_sec"] for r in summary), EXP_TOTAL[1], tol=1e-6)
    c.check("Сводка: макс секунд", max(r["max_sec"] for r in summary), EXP_TOTAL[2], tol=1e-6)

    # ---------- 2. Периоды против эталонного CSV ----------
    if FIXTURE.exists():
        ref = pd.read_csv(FIXTURE, parse_dates=["q_start", "q_end"])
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
        c.lines.append(f"[FAIL] нет фикстуры {FIXTURE}")
        c.failed += 1

    # ---------- 3. День-пример ----------
    example = engine.example_stats(checks, periods, config.EXAMPLE_STORE, config.EXAMPLE_DAY)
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


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(0 if run() else 1)
