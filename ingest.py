# -*- coding: utf-8 -*-
"""Слой загрузки: чтение CSV, фильтр по целевым магазинам, склейка, нормализация.

Вход : store_stores.csv (справочник) + store_checkout_queues.csv (чеки).
Выход : таблица чеков целевых магазинов ровно с 8 полями задания
        + метаданные (сколько строк, период, счётчики по магазинам).
"""
from pathlib import Path

import pandas as pd

import config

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


if __name__ == "__main__":
    ds = load_dataset()
    print(ds["meta"])
    print(ds["checks"].head())
