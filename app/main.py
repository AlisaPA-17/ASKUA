"""Команды сервиса: python -m app.main <команда>

  layers            таблица слоёв проекта
  status            проверить подключение: путь к базе и число строк в таблицах
  ingest [ФАЙЛ]     принять показания из Excel (meter_id, ts, value_kwh, power_kw, checksum)
  report            сводка по приборам и распределение отказов
  import1c [ФАЙЛ]   загрузить справочник приборов из Excel (meter_id, name)
  export1c [ФАЙЛ]   выгрузить сводку для 1С в Excel
"""
import argparse
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

from app.db import ROOT, connect, db_path, table_counts
from app.validate import Reading, validate

EXCHANGE = ROOT / "exchange"
READINGS_FILE = EXCHANGE / "readings_sample.xlsx"
METERS_FILE = EXCHANGE / "meters_1c.xlsx"
SUMMARY_FILE = EXCHANGE / "svodka_dlya_1c.xlsx"

LAYERS = [
    ("Вход", "Excel-файл с показаниями приборов", "app/main.py, ingest"),
    ("Проверка", "Диапазон, контрольная сумма, время", "app/validate.py"),
    ("Расчёт", "Сводка: принято/отклонено, причины", "SQL в app/main.py"),
    ("Хранение", "meter, reading, rejected (SQLite)", "db/ASKUA.db"),
    ("Отчёт", "Сводка в консоли и файл Excel для 1С", "report, export1c"),
    ("Тесты", "Границы, контрольная сумма, время, база", "tests/"),
]

# Расчёт: сводка по приборам (представление v_meter_summary создано в базе ASKUA)
REPORT_SQL = "SELECT * FROM v_meter_summary ORDER BY meter_id"

# Расчёт: распределение отказов по правилам (одна запись может нарушать несколько правил)
REASONS_SQL = """
SELECT 'range'    AS rule, COUNT(*) FROM rejected WHERE reason LIKE '%range:%'
UNION ALL
SELECT 'checksum' AS rule, COUNT(*) FROM rejected WHERE reason LIKE '%checksum:%'
UNION ALL
SELECT 'time'     AS rule, COUNT(*) FROM rejected WHERE reason LIKE '%time:%'
UNION ALL
SELECT 'meter'    AS rule, COUNT(*) FROM rejected WHERE reason LIKE '%meter:%'
UNION ALL
SELECT 'format'   AS rule, COUNT(*) FROM rejected WHERE reason LIKE '%format:%'
"""


# ---------- вход и проверка ----------

def parse_ts(value) -> datetime:
    if isinstance(value, datetime):
        return value
    if isinstance(value, str):
        return datetime.fromisoformat(value.strip())
    raise ValueError(f"не удалось прочитать время: {value!r}")


def reject(conn, meter_id, ts, raw: str, reason: str) -> None:
    conn.execute(
        "INSERT INTO rejected (meter_id, ts, raw, reason) VALUES (?, ?, ?, ?)",
        (meter_id, ts, raw, reason),
    )


def ingest_file(conn, path) -> tuple:
    """Принимает показания из Excel. Возвращает (принято, отклонено)."""
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    accepted = rejected = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row is None or all(c is None for c in row):
            continue
        raw = ";".join("" if c is None else str(c) for c in row)
        try:
            meter_id, ts, value, power, checksum = row[:5]
            r = Reading(str(meter_id).strip(), parse_ts(ts), float(value),
                        float(power), int(checksum))
        except (TypeError, ValueError) as e:
            reject(conn, None, None, raw, f"format: {e}")
            rejected += 1
            continue

        ts_text = r.ts.isoformat()
        if conn.execute("SELECT 1 FROM meter WHERE meter_id = ?", (r.meter_id,)).fetchone() is None:
            reject(conn, r.meter_id, ts_text, raw, "meter: неизвестный прибор")
            rejected += 1
            continue

        prev = conn.execute("SELECT MAX(ts) FROM reading WHERE meter_id = ?", (r.meter_id,)).fetchone()[0]
        reasons = validate(r, datetime.fromisoformat(prev) if prev else None)
        if reasons:
            reject(conn, r.meter_id, ts_text, raw, "; ".join(reasons))
            rejected += 1
        else:
            conn.execute(
                "INSERT INTO reading (meter_id, ts, value_kwh, power_kw, checksum) VALUES (?, ?, ?, ?, ?)",
                (r.meter_id, ts_text, r.value_kwh, r.power_kw, r.checksum),
            )
            accepted += 1
    wb.close()
    conn.commit()
    return accepted, rejected


# ---------- обмен с 1С ----------

def import_meters(conn, path) -> int:
    """Загружает справочник приборов из Excel (meter_id, name). Возвращает число строк."""
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    n = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or row[0] is None:
            continue
        meter_id, name = str(row[0]).strip(), str(row[1] if len(row) > 1 and row[1] is not None else row[0]).strip()
        conn.execute(
            "INSERT INTO meter (meter_id, name) VALUES (?, ?) "
            "ON CONFLICT(meter_id) DO UPDATE SET name = excluded.name",
            (meter_id, name),
        )
        n += 1
    wb.close()
    conn.commit()
    return n


def export_summary(conn, path) -> int:
    """Выгружает сводку в Excel для 1С. Возвращает число строк."""
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Сводка"
    ws.append(["Код прибора", "Наименование", "Принято", "Отклонено", "Макс. показание, кВт·ч", "Макс. мощность, кВт"])
    rows = conn.execute(REPORT_SQL).fetchall()
    for row in rows:
        ws.append(list(row))
    wb.save(path)
    return len(rows)


# ---------- команды ----------

def cmd_layers():
    for name, what, where in LAYERS:
        print(f"{name:<10} | {what:<42} | {where}")


def cmd_status():
    conn = connect()
    print(f"База данных: {db_path()}")
    for table, n in table_counts(conn).items():
        print(f"  {table:<9} {n}")


def cmd_ingest(path):
    conn = connect()
    ok, bad = ingest_file(conn, path)
    print(f"принято: {ok}, отклонено: {bad}")


def cmd_report():
    conn = connect()
    print(f"{'Код':<6} {'Прибор':<18} {'Принято':>8} {'Отклонено':>10} {'Макс. кВт·ч':>12} {'Макс. кВт':>10}")
    for code, name, ok, bad, vmax, pmax in conn.execute(REPORT_SQL):
        vmax = "-" if vmax is None else f"{vmax:.2f}"
        pmax = "-" if pmax is None else f"{pmax:.2f}"
        print(f"{code:<6} {name:<18} {ok:>8} {bad:>10} {vmax:>12} {pmax:>10}")
    total = conn.execute("SELECT COUNT(*) FROM rejected").fetchone()[0]
    print(f"\nвсего отклонено записей: {total}")
    for rule, n in conn.execute(REASONS_SQL):
        if n:
            print(f"  {rule:<9} {n}")


def cmd_import1c(path):
    conn = connect()
    print(f"загружено приборов: {import_meters(conn, path)}")


def cmd_export1c(path):
    conn = connect()
    print(f"выгружено строк: {export_summary(conn, path)} -> {path}")


def main(argv=None):
    try:
        return run(argv)
    except FileNotFoundError as e:
        print(e)
        return 1


def run(argv=None):
    p = argparse.ArgumentParser(prog="python -m app.main", description="Сервис АСКУЭ")
    sub = p.add_subparsers(dest="cmd", required=True)
    sub.add_parser("layers")
    sub.add_parser("status")
    sub.add_parser("report")
    for name, default in (("ingest", READINGS_FILE), ("import1c", METERS_FILE), ("export1c", SUMMARY_FILE)):
        s = sub.add_parser(name)
        s.add_argument("file", nargs="?", default=str(default))
    args = p.parse_args(argv)

    if args.cmd == "layers":
        cmd_layers()
    elif args.cmd == "status":
        cmd_status()
    elif args.cmd == "ingest":
        cmd_ingest(args.file)
    elif args.cmd == "report":
        cmd_report()
    elif args.cmd == "import1c":
        cmd_import1c(args.file)
    elif args.cmd == "export1c":
        cmd_export1c(args.file)
    return 0


if __name__ == "__main__":
    sys.exit(main())
