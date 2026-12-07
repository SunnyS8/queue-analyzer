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

import config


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

    import description
    import engine
    import ingest
    import report

    t0 = time.time()
    # конфигурация переопределяется аргументами (config как источник истины для текста)
    config.TARGET_STORES = list(args.targets)
    config.EXAMPLE_STORE = int(args.example_store)
    config.EXAMPLE_DAY = str(args.example_day)

    print(f"[1/4] Читаю CSV из {args.data_dir} ...")
    ds = ingest.load_dataset(args.data_dir, args.targets)
    meta = ds["meta"]
    checks = ds["checks"]
    print(f"      {meta['n_rows']} строк целевых магазинов "
          f"(всего в файле: {meta['n_checks_all']})")

    print("[2/4] Считаю периоды очереди ...")
    periods = engine.compute_periods(checks)
    summary = engine.summarize(periods, args.targets)
    example = engine.example_stats(checks, periods, args.example_store, args.example_day)
    quality = engine.data_quality(checks)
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
    desc_lines = description.build_description(meta, summary, example, quality)
    sql_text = (Path(__file__).parent / "templates" / "sql.txt").read_text(encoding="utf-8")

    print("[4/4] Собираю Excel (openpyxl, живые формулы) ...")
    out = args.out or (config.OUTPUT_DIR / config.OUTPUT_NAME)
    report.build_report(out, checks, periods, summary, example_df, desc_lines, sql_text)
    print(f"      готово за {time.time() - t0:.1f} с: {out}")
    return Path(out)


def main(argv=None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    args = parse_args(argv)
    out = run(args)
    if args.validate:
        import validate

        ok = validate.run(out_path=out, data_dir=args.data_dir)
        return 0 if ok else 1
    print(f"Отчёт: {out}")
    print("Запуск с --validate — сверка с эталоном тестового задания.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
