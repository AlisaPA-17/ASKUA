"""Команды сервиса: python -m app.main <команда>

  layers            таблица слоёв проекта
  status            проверить подключение: путь к базе и число строк в таблицах
  ingest [--file Ф]    принять показания из Excel (meter_id, ts, value_kwh, power_kw, checksum)
  report               сводка по приборам и распределение отказов
  trace [--file Ф] [--limit N]  журнал обработки: откуда пришла запись, какие проверки прошла, итог
  import1c [--file Ф]  загрузить справочник приборов из Excel 1С (Код, Наименование)
  export1c [--file Ф]  выгрузить сводку для 1С и файл со всеми данными (dannye_askua.xlsx)
  sync1c               обмен одной командой: загрузить справочник из 1С и выгрузить сводку для 1С
  watch1c [--interval С]  следить за файлом 1С и обновлять базу автоматически (остановка: Ctrl+C)
  serve [--interval С]    автоматический режим (для Docker): справочник из 1С + показания из папки exchange/incoming
"""
import argparse
import shutil
import sqlite3
import sys
import time
import zipfile
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException

from app.db import ROOT, connect, db_path, table_counts
from app.validate import Reading, run_checks

EXCHANGE = ROOT / "exchange"
READINGS_FILE = EXCHANGE / "readings_sample.xlsx"
METERS_FILE = EXCHANGE / "meters_1c.xlsx"
SUMMARY_FILE = EXCHANGE / "svodka_dlya_1c.xlsx"   # сводка для 1С (один лист)
FULL_FILE = EXCHANGE / "dannye_askua.xlsx"        # все данные: сводка, показания, отклонённые
INBOX = EXCHANGE / "incoming"      # сюда кладут файлы с показаниями
PROCESSED = EXCHANGE / "processed"  # принятые файлы переезжают сюда
FAILED = EXCHANGE / "failed"        # нечитаемые файлы переезжают сюда

LAYERS = [
    ("Вход", "Excel-файл с показаниями приборов", "app/main.py, ingest"),
    ("Проверка", "Диапазон, контрольная сумма, время", "app/validate.py"),
    ("Расчёт", "Сводка: принято/отклонено, причины", "SQL в app/main.py"),
    ("Хранение", "meter, reading, rejected (SQLite)", "db/ASKUA.db"),
    ("Отчёт", "Сводка в консоли и файл Excel для 1С", "report, export1c"),
    ("Журнал", "Трассировка: файл, проверки, итог", "таблица trace, команда trace"),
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
    """Время записи. Если указан часовой пояс (например, +03:00), он отбрасывается:
    остаётся время, записанное прибором (так же считается контрольная сумма)."""
    if isinstance(value, datetime):
        ts = value
    elif isinstance(value, str):
        ts = datetime.fromisoformat(value.strip())
    else:
        raise ValueError(f"не удалось прочитать время: {value!r}")
    return ts.replace(tzinfo=None)


def reject(conn, meter_id, ts, raw: str, reason: str) -> None:
    conn.execute(
        "INSERT INTO rejected (meter_id, ts, raw, reason) VALUES (?, ?, ?, ?)",
        (meter_id, ts, raw, reason),
    )


OK, FAIL, SKIP = "ok", "fail", "-"   # результат проверки в журнале обработки


def log_trace(conn, source, row_no, meter_id, ts, checks: dict, outcome: str, reason: str = None) -> None:
    """Журнал обработки: когда, из какого файла и какой строки пришла запись,
    какие проверки прошла и чем закончилась обработка (accepted / rejected)."""
    conn.execute(
        "INSERT INTO trace (source_file, row_no, meter_id, ts, check_format, check_meter, check_range,"
        " check_checksum, check_time, outcome, reason) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        (source, row_no, meter_id, ts,
         checks.get("format", SKIP), checks.get("meter", SKIP), checks.get("range", SKIP),
         checks.get("checksum", SKIP), checks.get("time", SKIP), outcome, reason),
    )


def _status(reason) -> str:
    return FAIL if reason else OK


def ingest_file(conn, path) -> tuple:
    """Принимает показания из Excel. Возвращает (принято, отклонено).
    Любая плохая строка отклоняется с причиной и не останавливает обработку файла."""
    source = Path(path).name
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    accepted = rejected = 0
    for row_no, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if row is None or all(c is None for c in row):
            continue
        raw = ";".join("" if c is None else str(c) for c in row)
        try:
            meter_id, ts, value, power, checksum = row[:5]
            r = Reading(str(meter_id).strip(), parse_ts(ts), float(value),
                        float(power), int(checksum))
        except (TypeError, ValueError, OverflowError) as e:
            reason = f"format: {e}"
            reject(conn, None, None, raw, reason)
            log_trace(conn, source, row_no, None, None, {"format": FAIL}, "rejected", reason)
            rejected += 1
            continue

        ts_text = r.ts.isoformat()
        checks = {"format": OK}
        if conn.execute("SELECT 1 FROM meter WHERE meter_id = ?", (r.meter_id,)).fetchone() is None:
            reason = "meter: неизвестный прибор"
            checks["meter"] = FAIL
            reject(conn, r.meter_id, ts_text, raw, reason)
            log_trace(conn, source, row_no, r.meter_id, ts_text, checks, "rejected", reason)
            rejected += 1
            continue
        checks["meter"] = OK

        last = conn.execute(
            "SELECT ts, value_kwh FROM reading WHERE meter_id = ? ORDER BY ts DESC LIMIT 1",
            (r.meter_id,)).fetchone()
        prev_ts = datetime.fromisoformat(last[0]) if last else None
        prev_value = last[1] if last else None
        try:
            results = run_checks(r, prev_ts, None, prev_value)
        except Exception as e:                  # непредвиденная ошибка в проверке не должна ронять весь файл
            reason = f"format: ошибка обработки записи ({e})"
            reject(conn, r.meter_id, ts_text, raw, reason)
            log_trace(conn, source, row_no, r.meter_id, ts_text, checks, "rejected", reason)
            rejected += 1
            continue
        checks.update({rule: _status(reason) for rule, reason in results.items()})
        reasons = [x for x in results.values() if x]
        if reasons:
            reason = "; ".join(reasons)
            reject(conn, r.meter_id, ts_text, raw, reason)
            log_trace(conn, source, row_no, r.meter_id, ts_text, checks, "rejected", reason)
            rejected += 1
        else:
            conn.execute(
                "INSERT INTO reading (meter_id, ts, value_kwh, power_kw, checksum) VALUES (?, ?, ?, ?, ?)",
                (r.meter_id, ts_text, r.value_kwh, r.power_kw, r.checksum),
            )
            log_trace(conn, source, row_no, r.meter_id, ts_text, checks, "accepted")
            accepted += 1
    wb.close()
    conn.commit()
    return accepted, rejected


# ---------- обмен с 1С (файлы Excel .xlsx) ----------
# Формат описан в README.md и docs/exchange.md.

class ExchangeError(Exception):
    """Ошибка формата файла обмена."""


CODE_HEADERS = {"код", "meter_id", "code"}
NAME_HEADERS = {"наименование", "name", "название"}


def _cell_text(value) -> str:
    """Значение ячейки как текст: число 1.0 становится '1', пробелы по краям убираются."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def import_meters(conn, path) -> tuple:
    """Загружает справочник приборов из Excel 1С.

    Первая строка - заголовки, колонки ищутся по названиям («Код»/meter_id, «Наименование»/name),
    порядок колонок не важен. Ключ - код прибора. Новые приборы добавляются, существующие
    обновляются. Возвращает (добавлено, обновлено).
    """
    if not Path(path).is_file():
        raise FileNotFoundError(f"Файл обмена не найден: {path}\nСохраните выгрузку из 1С в папку exchange.")
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = wb.active.iter_rows(values_only=True)
        header = next(rows, None)
        headers = [_cell_text(h).lower() for h in (header or [])]
        code_i = next((i for i, h in enumerate(headers) if h in CODE_HEADERS), None)
        name_i = next((i for i, h in enumerate(headers) if h in NAME_HEADERS), None)
        if code_i is None:
            raise ExchangeError(f"В файле {Path(path).name} нет колонки «Код». "
                                "Первая строка листа должна содержать заголовки: Код, Наименование.")
        added = updated = 0
        for row in rows:
            code = _cell_text(row[code_i]) if code_i < len(row) else ""
            if not code:
                continue  # пустая строка или хвост листа
            name = _cell_text(row[name_i]) if name_i is not None and name_i < len(row) else ""
            name = name or code
            exists = conn.execute("SELECT 1 FROM meter WHERE meter_id = ?", (code,)).fetchone()
            conn.execute(
                "INSERT INTO meter (meter_id, name) VALUES (?, ?) "
                "ON CONFLICT(meter_id) DO UPDATE SET name = excluded.name",
                (code, name),
            )
            if exists:
                updated += 1
            else:
                added += 1
    finally:
        wb.close()
    conn.commit()
    return added, updated


def export_summary(conn, path) -> int:
    """Выгружает сводку в Excel для 1С. Файл создаётся заново. Возвращает число строк.

    Прибор без показаний попадает в файл с нулями и пустыми значениями.
    """
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Сводка"
    ws.append(["Код", "Наименование", "Принято", "Отклонено", "Макс. показание, кВт·ч", "Макс. мощность, кВт"])
    rows = conn.execute(REPORT_SQL).fetchall()
    for row in rows:
        ws.append(list(row))
    wb.save(path)
    return len(rows)


def _style_sheet(ws) -> None:
    """Оформление листа: жирный заголовок, ширина колонок, закреплённая первая строка, фильтр."""
    header_fill = PatternFill("solid", fgColor="DDEBF7")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for i, column in enumerate(ws.columns, start=1):
        longest = max((len(str(c.value)) for c in column if c.value is not None), default=8)
        ws.column_dimensions[get_column_letter(i)].width = min(max(longest + 2, 10), 55)
    ws.freeze_panes = "A2"
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions


def export_full(conn, path) -> tuple:
    """Выгружает все данные в один файл Excel: листы «Сводка», «Показания», «Отклонённые».

    Файл создаётся заново. Возвращает (строк сводки, показаний, отклонённых).
    """
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    ws = wb.active
    ws.title = "Сводка"
    ws.append(["Код", "Наименование", "Принято", "Отклонено", "Макс. показание, кВт·ч", "Макс. мощность, кВт"])
    summary = conn.execute(REPORT_SQL).fetchall()
    for row in summary:
        ws.append(list(row))

    ws = wb.create_sheet("Показания")
    ws.append(["Код прибора", "Время", "Показание, кВт·ч", "Мощность, кВт", "Контрольная сумма"])
    readings = conn.execute(
        "SELECT meter_id, ts, value_kwh, power_kw, checksum FROM reading ORDER BY meter_id, ts").fetchall()
    for row in readings:
        ws.append(list(row))

    ws = wb.create_sheet("Отклонённые")
    ws.append(["Код прибора", "Время", "Причина отказа", "Исходная строка", "Добавлено"])
    rejected = conn.execute(
        "SELECT meter_id, ts, reason, raw, created_at FROM rejected ORDER BY id").fetchall()
    for row in rejected:
        ws.append(list(row))

    for sheet in wb.worksheets:
        _style_sheet(sheet)
    wb.save(path)
    return len(summary), len(readings), len(rejected)


def sync_1c(conn, meters_path, summary_path, full_path=None) -> tuple:
    """Полный цикл обмена: справочник из 1С -> база -> сводка для 1С (и полная выгрузка данных).
    Возвращает (добавлено, обновлено, строк сводки)."""
    added, updated = import_meters(conn, meters_path)
    rows = export_summary(conn, summary_path)
    if full_path:
        export_full(conn, full_path)
    return added, updated, rows


class Watcher1C:
    """Следит за файлом справочника из 1С. Когда 1С записывает новый файл, обновляет базу и сводку.

    Вызов poll() проверяет файл один раз: True - обмен выполнен, False - ничего не изменилось
    или файл пока нельзя прочитать (повтор произойдёт, когда файл изменится или освободится).
    """

    FORMAT_ERRORS = (ExchangeError, zipfile.BadZipFile, InvalidFileException)

    def __init__(self, meters_path, summary_path, connect_fn=None, full_path=None):
        self.meters_path = Path(meters_path)
        self.summary_path = summary_path
        self.full_path = full_path
        self.connect_fn = connect_fn or connect
        self.last_mtime = None      # версия файла, уже обработанная успешно (или признанная негодной)
        self.last_error = None

    def poll(self, settle: float = 0.5, sleep=time.sleep) -> bool:
        if not self.meters_path.is_file():
            return False
        mtime = self.meters_path.stat().st_mtime
        if mtime == self.last_mtime:
            return False
        sleep(settle)  # 1С может ещё дописывать файл
        if self.meters_path.stat().st_mtime != mtime:
            return False  # файл ещё меняется, проверим при следующем опросе
        conn = None
        try:
            conn = self.connect_fn()
            added, updated, rows = sync_1c(conn, self.meters_path, self.summary_path, self.full_path)
        except self.FORMAT_ERRORS as e:
            self._report(f"файл от 1С пока не читается: {e}")
            self.last_mtime = mtime  # не повторять, пока 1С не запишет файл заново
            return False
        except Exception as e:  # база занята, файл заблокирован и т.п.: повторим на следующем опросе
            self._report(f"обмен отложен: {e}")
            return False
        finally:
            if conn is not None:
                conn.close()
        self.last_mtime = mtime
        self.last_error = None
        print(f"{datetime.now():%H:%M:%S} справочник: добавлено {added}, обновлено {updated}; сводка: {rows} строк")
        return True

    def _report(self, text):
        if text != self.last_error:  # одну и ту же ошибку не повторяем каждые две секунды
            print(f"{datetime.now():%H:%M:%S} {text}")
            self.last_error = text


class InboxWatcher:
    """Следит за папкой exchange/incoming. Каждый новый файл Excel с показаниями принимается в базу,
    после чего переносится в processed/ (успех) или failed/ (файл нечитаем). Сводка для 1С обновляется.

    poll() возвращает число обработанных файлов.
    """

    MAX_ATTEMPTS = 5   # сколько раз пробовать файл при временных ошибках, прежде чем отправить в failed/

    def __init__(self, inbox, processed, failed, summary_path, connect_fn=None, full_path=None):
        self.inbox, self.processed, self.failed = Path(inbox), Path(processed), Path(failed)
        self.summary_path = summary_path
        self.full_path = full_path
        self.connect_fn = connect_fn or connect
        self.attempts = {}
        self.last_error = {}

    def _stable(self, path, settle, sleep) -> bool:
        """Файл не дописывается: размер не меняется за время ожидания."""
        size = path.stat().st_size
        sleep(settle)
        return path.exists() and path.stat().st_size == size

    def _move(self, path, folder) -> None:
        target = folder / f"{datetime.now():%Y%m%d_%H%M%S}_{path.name}"
        shutil.move(str(path), str(target))

    def _say(self, name, text) -> None:
        if self.last_error.get(name) != text:   # одну и ту же ошибку не повторяем каждые несколько секунд
            print(f"{datetime.now():%H:%M:%S} {name}: {text}")
            self.last_error[name] = text

    def poll(self, settle: float = 1.0, sleep=time.sleep) -> int:
        for folder in (self.inbox, self.processed, self.failed):
            folder.mkdir(parents=True, exist_ok=True)
        done = 0
        for path in sorted(self.inbox.glob("*.xlsx")):
            if path.name.startswith("~$"):      # временный файл открытого Excel
                continue
            if not self._stable(path, settle, sleep):
                continue
            conn = None
            try:
                conn = self.connect_fn()
                ok, bad = ingest_file(conn, path)
                export_summary(conn, self.summary_path)
                if self.full_path:
                    export_full(conn, self.full_path)
            except Watcher1C.FORMAT_ERRORS as e:
                print(f"{datetime.now():%H:%M:%S} {path.name}: файл не читается ({e}), перенесён в failed/")
                self._move(path, self.failed)
                continue
            except Exception as e:              # база занята, нет базы и т.п.: попробуем позже
                self.attempts[path.name] = self.attempts.get(path.name, 0) + 1
                if self.attempts[path.name] >= self.MAX_ATTEMPTS:
                    print(f"{datetime.now():%H:%M:%S} {path.name}: не удалось принять ({e}), перенесён в failed/")
                    self._move(path, self.failed)
                else:
                    self._say(path.name, f"приём отложен: {e}")
                continue
            finally:
                if conn is not None:
                    conn.close()
            self.attempts.pop(path.name, None)
            self.last_error.pop(path.name, None)
            try:
                self._move(path, self.processed)
            except OSError as e:
                self._say(path.name, f"принят, но не перенесён в processed/: {e}")
            print(f"{datetime.now():%H:%M:%S} {path.name}: принято {ok}, отклонено {bad}")
            done += 1
        return done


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


def cmd_trace(file, limit):
    conn = connect()
    sql = ("SELECT logged_at, source_file, row_no, meter_id, ts, check_format, check_meter, check_range,"
           " check_checksum, check_time, outcome, reason FROM trace")
    params = []
    if file:
        sql += " WHERE source_file = ?"
        params.append(Path(file).name)
    sql += " ORDER BY id DESC LIMIT ?"
    params.append(limit)
    rows = conn.execute(sql, params).fetchall()[::-1]
    print("время обработки     | файл:строка | прибор | время записи | формат/прибор/диапазон/сумма/время | итог")
    for logged, src, n, meter, ts, f, m, rg, cs, tm, outcome, reason in rows:
        line = (f"{logged} | {src}:{n} | {meter or '-'} | {ts or '-'} | "
                f"{f}/{m}/{rg}/{cs}/{tm} | {outcome}")
        print(line + (f" ({reason})" if reason else ""))
    if not rows:
        print("журнал пуст")


def cmd_import1c(path):
    conn = connect()
    added, updated = import_meters(conn, path)
    print(f"справочник: добавлено {added}, обновлено {updated}")


def cmd_export1c(path):
    conn = connect()
    print(f"выгружено строк: {export_summary(conn, path)} -> {path}")
    s, r, j = export_full(conn, FULL_FILE)
    print(f"все данные (сводка {s}, показания {r}, отклонённые {j}) -> {FULL_FILE}")


def cmd_sync1c(meters_path, summary_path):
    conn = connect()
    added, updated, rows = sync_1c(conn, meters_path, summary_path, FULL_FILE)
    print(f"справочник: добавлено {added}, обновлено {updated}")
    print(f"сводка: выгружено строк {rows} -> {summary_path}")


def cmd_watch1c(meters_path, summary_path, interval):
    watcher = Watcher1C(meters_path, summary_path, full_path=FULL_FILE)
    print(f"Слежу за файлом: {meters_path}")
    print("Меняйте справочник в 1С - база обновится сама. Остановить: Ctrl+C")
    try:
        while True:
            watcher.poll()
            time.sleep(interval)
    except KeyboardInterrupt:
        print("\nНаблюдение остановлено.")


def cmd_serve(interval):
    """Автоматический режим: работает постоянно, пока не остановят (Ctrl+C или docker stop)."""
    meters = Watcher1C(METERS_FILE, SUMMARY_FILE, full_path=FULL_FILE)
    inbox = InboxWatcher(INBOX, PROCESSED, FAILED, SUMMARY_FILE, full_path=FULL_FILE)
    print(f"База данных: {db_path()}")
    print(f"Справочник из 1С:    {METERS_FILE}")
    print(f"Показания (папка):   {INBOX}")
    print("Автоматический режим запущен. Остановить: Ctrl+C / docker compose down")
    try:
        while True:
            meters.poll()
            inbox.poll()
            time.sleep(interval)
    except KeyboardInterrupt:
        print("\nОстановлено.")


def main(argv=None):
    try:
        return run(argv)
    except (FileNotFoundError, ExchangeError) as e:
        print(e)
        return 1


def run(argv=None):
    p = argparse.ArgumentParser(prog="python -m app.main", description="Сервис АСКУЭ")
    sub = p.add_subparsers(dest="cmd", required=True)
    sub.add_parser("layers")
    sub.add_parser("status")
    sub.add_parser("report")
    t = sub.add_parser("trace")
    t.add_argument("--file", default=None, help="показать записи только из этого файла")
    t.add_argument("--limit", type=int, default=50, help="сколько последних записей показать")
    for name, default in (("ingest", READINGS_FILE), ("import1c", METERS_FILE), ("export1c", SUMMARY_FILE)):
        s = sub.add_parser(name)
        s.add_argument("--file", default=str(default), help="путь к файлу")
    s = sub.add_parser("sync1c")
    s.add_argument("--meters", default=str(METERS_FILE), help="справочник из 1С")
    s.add_argument("--summary", default=str(SUMMARY_FILE), help="куда выгрузить сводку")
    w = sub.add_parser("watch1c")
    w.add_argument("--meters", default=str(METERS_FILE), help="файл справочника из 1С")
    w.add_argument("--summary", default=str(SUMMARY_FILE), help="куда выгружать сводку")
    w.add_argument("--interval", type=float, default=2.0, help="период опроса файла, секунд")
    sv = sub.add_parser("serve")
    sv.add_argument("--interval", type=float, default=3.0, help="период опроса папок, секунд")
    args = p.parse_args(argv)

    if args.cmd == "layers":
        cmd_layers()
    elif args.cmd == "status":
        cmd_status()
    elif args.cmd == "ingest":
        cmd_ingest(args.file)
    elif args.cmd == "report":
        cmd_report()
    elif args.cmd == "trace":
        cmd_trace(args.file, args.limit)
    elif args.cmd == "import1c":
        cmd_import1c(args.file)
    elif args.cmd == "export1c":
        cmd_export1c(args.file)
    elif args.cmd == "sync1c":
        cmd_sync1c(args.meters, args.summary)
    elif args.cmd == "watch1c":
        cmd_watch1c(args.meters, args.summary, args.interval)
    elif args.cmd == "serve":
        cmd_serve(args.interval)
    return 0


if __name__ == "__main__":
    sys.exit(main())
