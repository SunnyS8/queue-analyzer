# -*- coding: utf-8 -*-
"""Сборка автономного однофайлового скрипта queue_analyzer.py из модулей проекта.

Зачем: один файл удобно прикладывать к тестовому заданию — читатель видит
всю логику целиком, а скрипт запускается сам по себе (нужны только pandas
и openpyxl). Сборка идемпотентна: перезапуск пересобирает файл из модулей.

Запуск: python build_singlefile.py
"""
from pathlib import Path

ROOT = Path(__file__).resolve().parent

# импорты внутренних модулей, которые после склейки становятся не нужны
STRIP_PREFIXES = (
    "import config",
    "import description",
    "import engine",
    "import ingest",
    "import report",
    "import validate",
)

# точечные вызовы внутренних модулей -> обычные функции
REWRITE = {
    "engine.compute_periods": "compute_periods",
    "engine.summarize": "summarize",
    "engine.example_stats": "example_stats",
    "engine.data_quality": "data_quality",
    "description.build_description": "build_description",
    "report.build_report": "build_report",
    "ingest.load_dataset": "load_dataset",
    "validate.run": "run_validation",
    "def run(out_path": "def run_validation(out_path",
}


def read(name: str) -> str:
    return (ROOT / name).read_text(encoding="utf-8")


def strip_module(src: str, keep_main: bool = False) -> str:
    """Убирает импорты внутренних модулей и (если не нужен) блок __main__."""
    lines = src.splitlines()
    if not keep_main:
        for i, ln in enumerate(lines):
            if ln.startswith('if __name__ == "__main__":'):
                lines = lines[:i]  # хвостовой блок -> отрезаем
                break
    out = []
    for ln in lines:
        s = ln.strip()
        if any(s.startswith(p) for p in STRIP_PREFIXES):
            continue
        out.append(ln)
    return "\n".join(out)


def apply_rewrites(src: str) -> str:
    for old, new in REWRITE.items():
        src = src.replace(old, new)
    return src


def embed_triple(text: str, what: str) -> str:
    assert '"""' not in text, f"{what}: содержит тройные кавычки"
    assert "\\" not in text, f"{what}: содержит обратные слэши"
    return text


def indent_config(src: str) -> str:
    """config.py -> class config: (namespace, чтобы config.X продолжал работать)."""
    lines = src.splitlines()
    assert lines[0].startswith("# -*- coding"), lines[0]
    # строки: [0] coding, [1] docstring, [2] from pathlib import Path, [3:] ...
    body = []
    for ln in lines[3:]:
        body.append(("    " + ln) if ln.strip() else "")
    return "\n".join(
        ["from pathlib import Path", "", "class config:", '    """Конфигурация пайплайна (в собранном файле — namespace)."""']
        + body[1:]  # docstring класса задали выше, оригинальный пропускаем
    )


def banner(name: str) -> str:
    return f"\n\n# {'=' * 20} {name} {'=' * 20}\n"


def main() -> None:
    # --- источники ---
    config_src = indent_config(read("config.py"))
    ingest_src = apply_rewrites(strip_module(read("ingest.py")))
    engine_src = strip_module(read("engine.py"))
    desc_src = strip_module(read("description.py"))
    report_src = strip_module(read("report.py"))

    # --- validate: встроенный fixture + переименование run ---
    val_src = strip_module(read("validate.py"))
    val_src = apply_rewrites(val_src)
    val_src = val_src.replace(
        'FIXTURE = Path(__file__).parent / "tests" / "fixtures" / "queue_periods_ref.csv"',
        'FIXTURE_CSV = """\\\n' + read("tests/fixtures/queue_periods_ref.csv").rstrip("\n") + '\n"""',
    )
    val_src = val_src.replace("if FIXTURE.exists():", "if FIXTURE_CSV:")
    val_src = val_src.replace(
        'ref = pd.read_csv(FIXTURE, parse_dates=["q_start", "q_end"])',
        'ref = pd.read_csv(io.StringIO(FIXTURE_CSV), parse_dates=["q_start", "q_end"])',
    )
    val_src = val_src.replace("нет фикстуры {FIXTURE}", "нет фикстуры")
    val_src = val_src.replace("import sys\n", "import io\nimport sys\n", 1)
    assert "FIXTURE," not in val_src and "{FIXTURE}" not in val_src, "fixture не встроена"

    # --- main: sql.txt в константу, validate -> run_validation ---
    main_src = strip_module(read("main.py"), keep_main=True)
    main_src = apply_rewrites(main_src)
    old_sql = 'sql_text = (Path(__file__).parent / "templates" / "sql.txt").read_text(encoding="utf-8")'
    assert old_sql in main_src, "не найдено чтение sql.txt"
    main_src = main_src.replace(old_sql, "sql_text = SQL_TEXT")
    assert "validate.run" not in main_src and "Path(__file__).parent /" not in main_src

    sql_text = embed_triple(read("templates/sql.txt"), "sql.txt")

    # --- сборка ---
    header = '''# -*- coding: utf-8 -*-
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
'''
    parts = [
        header,
        banner("config.py") + config_src,
        banner("ingest.py") + ingest_src,
        banner("engine.py") + engine_src,
        banner("description.py") + desc_src,
        banner("report.py") + report_src,
        banner("validate.py") + val_src,
        banner("templates/sql.txt") + 'SQL_TEXT = """\\\n' + sql_text.rstrip("\n") + '\n"""\n',
        banner("main.py") + main_src,
    ]
    out = ROOT / "queue_analyzer.py"
    out.write_text("".join(parts) + "\n", encoding="utf-8")
    print(f"собрано: {out} ({out.stat().st_size} байт)")


if __name__ == "__main__":
    main()
