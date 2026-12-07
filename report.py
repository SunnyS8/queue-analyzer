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

import config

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
