# -*- coding: utf-8 -*-
"""Конфигурация пайплайна: пути к данным, целевые магазины, день-пример."""
from pathlib import Path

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
