import os
import shutil
import time
from datetime import datetime

from openpyxl import Workbook, load_workbook

from app.db import connect, db_path
from app.main import (ExchangeError, InboxWatcher, Watcher1C, export_full, export_summary,
                      import_meters, ingest_file, sync_1c)
from app.validate import calc_checksum


def make_conn(tmp_path):
    """Копия настоящей базы db/ASKUA.db во временной папке; показания и отказы очищены,
    справочник приборов остаётся. Основная база тестами не меняется."""
    copy = tmp_path / "test.db"
    shutil.copy(db_path(), copy)
    conn = connect(str(copy))
    conn.execute("DELETE FROM reading")
    conn.execute("DELETE FROM rejected")
    conn.execute("DELETE FROM trace")
    conn.commit()
    return conn


def make_xlsx(path, rows):
    wb = Workbook()
    ws = wb.active
    ws.append(["meter_id", "ts", "value_kwh", "power_kw", "checksum"])
    for r in rows:
        ws.append(r)
    wb.save(path)


def good(meter, ts, value=100.0, power=1.5):
    return [meter, ts, value, power, calc_checksum(meter, ts, value, power)]


def test_database_has_required_objects():
    conn = connect()
    names = {r[0] for r in conn.execute("SELECT name FROM sqlite_master")}
    assert {"meter", "reading", "rejected", "v_meter_summary"} <= names


def test_ingest_splits_accepted_and_rejected(tmp_path):
    conn = make_conn(tmp_path)
    t1, t2 = datetime(2026, 12, 1, 8, 0), datetime(2026, 12, 1, 8, 30)
    bad_sum = good("M001", t2)
    bad_sum[4] += 1
    make_xlsx(tmp_path / "r.xlsx", [
        good("M001", t1),
        bad_sum,
        good("M001", t2, value=-5.0),
    ])
    ok, bad = ingest_file(conn, tmp_path / "r.xlsx")
    assert (ok, bad) == (1, 2)
    reasons = [r[0] for r in conn.execute("SELECT reason FROM rejected")]
    assert any(r.startswith("checksum") for r in reasons)
    assert any("range" in r for r in reasons)


def test_unknown_meter_rejected(tmp_path):
    conn = make_conn(tmp_path)
    make_xlsx(tmp_path / "r.xlsx", [good("M999", datetime(2026, 12, 1, 8, 0))])
    assert ingest_file(conn, tmp_path / "r.xlsx") == (0, 1)
    assert conn.execute("SELECT reason FROM rejected").fetchone()[0].startswith("meter")


def test_time_is_checked_against_database(tmp_path):
    conn = make_conn(tmp_path)
    make_xlsx(tmp_path / "a.xlsx", [good("M001", datetime(2026, 12, 1, 9, 0))])
    make_xlsx(tmp_path / "b.xlsx", [good("M001", datetime(2026, 12, 1, 8, 0))])
    assert ingest_file(conn, tmp_path / "a.xlsx") == (1, 0)
    assert ingest_file(conn, tmp_path / "b.xlsx") == (0, 1)


def test_broken_row_goes_to_rejected_as_format(tmp_path):
    conn = make_conn(tmp_path)
    make_xlsx(tmp_path / "r.xlsx", [["M001", "не дата", 1, 1, 1]])
    assert ingest_file(conn, tmp_path / "r.xlsx") == (0, 1)
    assert conn.execute("SELECT reason FROM rejected").fetchone()[0].startswith("format")


def test_summary_view_counts(tmp_path):
    conn = make_conn(tmp_path)
    bad = good("M002", datetime(2026, 12, 1, 8, 0))
    bad[4] += 1
    make_xlsx(tmp_path / "r.xlsx", [good("M001", datetime(2026, 12, 1, 8, 0)), bad])
    ingest_file(conn, tmp_path / "r.xlsx")
    rows = {r[0]: r for r in conn.execute("SELECT * FROM v_meter_summary")}
    assert rows["M001"][2:4] == (1, 0)
    assert rows["M002"][2:4] == (0, 1)


# ---------- обмен с 1С (Excel) ----------

def make_meters_xlsx(path, rows, header=("Код", "Наименование")):
    wb = Workbook()
    ws = wb.active
    if header:
        ws.append(list(header))
    for r in rows:
        ws.append(list(r))
    wb.save(path)


def test_import_adds_and_updates(tmp_path):
    conn = make_conn(tmp_path)
    make_meters_xlsx(tmp_path / "m.xlsx", [("M001", "Переименован"), ("M005", "Новый прибор")])
    assert import_meters(conn, tmp_path / "m.xlsx") == (1, 1)
    assert conn.execute("SELECT name FROM meter WHERE meter_id='M005'").fetchone()[0] == "Новый прибор"
    assert conn.execute("SELECT name FROM meter WHERE meter_id='M001'").fetchone()[0] == "Переименован"


def test_import_twice_does_not_duplicate(tmp_path):
    conn = make_conn(tmp_path)
    make_meters_xlsx(tmp_path / "m.xlsx", [("M005", "Новый прибор")])
    assert import_meters(conn, tmp_path / "m.xlsx") == (1, 0)
    assert import_meters(conn, tmp_path / "m.xlsx") == (0, 1)
    assert conn.execute("SELECT COUNT(*) FROM meter WHERE meter_id='M005'").fetchone()[0] == 1


def test_import_normalizes_codes_and_skips_blank_rows(tmp_path):
    conn = make_conn(tmp_path)
    make_meters_xlsx(tmp_path / "m.xlsx", [(" M006 ", "Склад 2"), (None, None), ("", "без кода")])
    assert import_meters(conn, tmp_path / "m.xlsx") == (1, 0)
    assert conn.execute("SELECT name FROM meter WHERE meter_id='M006'").fetchone()[0] == "Склад 2"


def test_import_numeric_code_is_text(tmp_path):
    conn = make_conn(tmp_path)
    make_meters_xlsx(tmp_path / "m.xlsx", [(101.0, "Прибор с числовым кодом")])
    assert import_meters(conn, tmp_path / "m.xlsx") == (1, 0)
    assert conn.execute("SELECT name FROM meter WHERE meter_id='101'").fetchone()[0] == "Прибор с числовым кодом"


def test_import_reads_columns_by_name(tmp_path):
    conn = make_conn(tmp_path)
    make_meters_xlsx(tmp_path / "m.xlsx", [("Котельная", "M007")], header=("Наименование", "Код"))
    assert import_meters(conn, tmp_path / "m.xlsx") == (1, 0)
    assert conn.execute("SELECT name FROM meter WHERE meter_id='M007'").fetchone()[0] == "Котельная"


def test_import_accepts_english_headers(tmp_path):
    conn = make_conn(tmp_path)
    make_meters_xlsx(tmp_path / "m.xlsx", [("M008", "Прибор")], header=("meter_id", "name"))
    assert import_meters(conn, tmp_path / "m.xlsx") == (1, 0)


def test_import_without_code_column_gives_clear_error(tmp_path):
    conn = make_conn(tmp_path)
    make_meters_xlsx(tmp_path / "m.xlsx", [("M009", "Прибор")], header=("Номер", "Название прибора"))
    try:
        import_meters(conn, tmp_path / "m.xlsx")
        assert False, "ожидалась ошибка формата"
    except ExchangeError as e:
        assert "Код" in str(e)


def test_import_missing_file(tmp_path):
    conn = make_conn(tmp_path)
    try:
        import_meters(conn, tmp_path / "net.xlsx")
        assert False, "ожидалась ошибка: файла нет"
    except FileNotFoundError:
        pass


def test_export_summary_xlsx(tmp_path):
    conn = make_conn(tmp_path)
    make_xlsx(tmp_path / "r.xlsx", [good("M001", datetime(2026, 12, 1, 8, 0), value=100.0, power=1.5)])
    ingest_file(conn, tmp_path / "r.xlsx")
    out = tmp_path / "svodka.xlsx"
    meters = conn.execute("SELECT COUNT(*) FROM meter").fetchone()[0]
    assert export_summary(conn, out) == meters
    rows = list(load_workbook(out).active.iter_rows(values_only=True))
    assert rows[0] == ("Код", "Наименование", "Принято", "Отклонено", "Макс. показание, кВт·ч", "Макс. мощность, кВт")
    by_code = {r[0]: r for r in rows[1:]}
    assert by_code["M001"][2:] == (1, 0, 100.0, 1.5)
    # прибор без показаний: нули и пустые значения
    assert by_code["M002"][2:] == (0, 0, None, None)


def test_export_overwrites_file(tmp_path):
    conn = make_conn(tmp_path)
    out = tmp_path / "svodka.xlsx"
    make_meters_xlsx(out, [("старое", "старое")])
    export_summary(conn, out)
    values = [c for r in load_workbook(out).active.iter_rows(values_only=True) for c in r]
    assert "старое" not in values


def test_sync_1c_full_cycle(tmp_path):
    conn = make_conn(tmp_path)
    make_meters_xlsx(tmp_path / "m.xlsx", [("M001", "Ввод 1"), ("M010", "Новый")])
    added, updated, rows = sync_1c(conn, tmp_path / "m.xlsx", tmp_path / "s.xlsx")
    assert (added, updated) == (1, 1)
    codes = [r[0] for r in load_workbook(tmp_path / "s.xlsx").active.iter_rows(min_row=2, values_only=True)]
    assert "M010" in codes and len(codes) == rows


# ---------- автоматическое наблюдение за файлом 1С ----------

def _touch_newer(path, seconds=10):
    """Сдвигает время изменения файла вперёд: имитация новой записи файла из 1С."""
    t = time.time() + seconds
    os.utime(path, (t, t))


def make_watcher(tmp_path):
    make_conn(tmp_path).close()            # копия настоящей базы в tmp_path / "test.db"
    db_file = str(tmp_path / "test.db")
    return Watcher1C(tmp_path / "m.xlsx", tmp_path / "s.xlsx", connect_fn=lambda: connect(db_file)), db_file


def meter_name(db_file, code):
    row = connect(db_file).execute("SELECT name FROM meter WHERE meter_id=?", (code,)).fetchone()
    return row[0] if row else None


def test_watcher_waits_for_file(tmp_path):
    w, _ = make_watcher(tmp_path)
    assert w.poll(settle=0, sleep=lambda s: None) is False


def test_watcher_imports_new_file_and_ignores_unchanged(tmp_path):
    w, db = make_watcher(tmp_path)
    make_meters_xlsx(tmp_path / "m.xlsx", [("M020", "Из 1С")])
    assert w.poll(settle=0, sleep=lambda s: None) is True
    assert meter_name(db, "M020") == "Из 1С"
    assert (tmp_path / "s.xlsx").is_file()                       # сводка выгружена
    assert w.poll(settle=0, sleep=lambda s: None) is False       # файл не менялся


def test_watcher_picks_up_changes(tmp_path):
    w, db = make_watcher(tmp_path)
    make_meters_xlsx(tmp_path / "m.xlsx", [("M020", "Старое имя")])
    w.poll(settle=0, sleep=lambda s: None)
    make_meters_xlsx(tmp_path / "m.xlsx", [("M020", "Новое имя"), ("M021", "Ещё прибор")])
    _touch_newer(tmp_path / "m.xlsx")
    assert w.poll(settle=0, sleep=lambda s: None) is True
    assert meter_name(db, "M020") == "Новое имя"
    assert meter_name(db, "M021") == "Ещё прибор"


def test_watcher_survives_broken_file_and_recovers(tmp_path):
    w, db = make_watcher(tmp_path)
    (tmp_path / "m.xlsx").write_bytes(b"this is not an xlsx file")
    assert w.poll(settle=0, sleep=lambda s: None) is False       # не падает
    make_meters_xlsx(tmp_path / "m.xlsx", [("M022", "После сбоя")])
    _touch_newer(tmp_path / "m.xlsx", 20)
    assert w.poll(settle=0, sleep=lambda s: None) is True
    assert meter_name(db, "M022") == "После сбоя"


def test_watcher_skips_file_that_is_still_being_written(tmp_path):
    w, db = make_watcher(tmp_path)
    make_meters_xlsx(tmp_path / "m.xlsx", [("M023", "Недописан")])
    # за время ожидания файл изменился: обмен откладывается
    assert w.poll(settle=0, sleep=lambda s: _touch_newer(tmp_path / "m.xlsx", 30)) is False
    assert meter_name(db, "M023") is None
    assert w.poll(settle=0, sleep=lambda s: None) is True
    assert meter_name(db, "M023") == "Недописан"


# ---------- папка входящих файлов с показаниями ----------

def make_inbox(tmp_path):
    make_conn(tmp_path).close()
    db_file = str(tmp_path / "test.db")
    w = InboxWatcher(tmp_path / "in", tmp_path / "done", tmp_path / "bad", tmp_path / "s.xlsx",
                     connect_fn=lambda: connect(db_file))
    (tmp_path / "in").mkdir()
    return w, db_file


def readings_count(db_file):
    return connect(db_file).execute("SELECT COUNT(*) FROM reading").fetchone()[0]


NOSLEEP = dict(settle=0, sleep=lambda s: None)


def test_inbox_ingests_file_and_moves_it(tmp_path):
    w, db = make_inbox(tmp_path)
    make_xlsx(tmp_path / "in" / "r1.xlsx", [good("M001", datetime(2026, 12, 1, 8, 0))])
    assert w.poll(**NOSLEEP) == 1
    assert readings_count(db) == 1
    assert not list((tmp_path / "in").glob("*.xlsx"))
    assert len(list((tmp_path / "done").glob("*_r1.xlsx"))) == 1
    assert (tmp_path / "s.xlsx").is_file()                       # сводка для 1С обновлена


def test_inbox_ignores_excel_temp_and_other_files(tmp_path):
    w, db = make_inbox(tmp_path)
    (tmp_path / "in" / "~$r1.xlsx").write_bytes(b"temp")
    (tmp_path / "in" / "notes.txt").write_text("не Excel", encoding="utf-8")
    assert w.poll(**NOSLEEP) == 0
    assert (tmp_path / "in" / "~$r1.xlsx").exists() and (tmp_path / "in" / "notes.txt").exists()


def test_inbox_moves_broken_file_to_failed(tmp_path):
    w, db = make_inbox(tmp_path)
    (tmp_path / "in" / "bad.xlsx").write_bytes(b"this is not an xlsx file")
    assert w.poll(**NOSLEEP) == 0
    assert len(list((tmp_path / "bad").glob("*_bad.xlsx"))) == 1
    assert not (tmp_path / "in" / "bad.xlsx").exists()


def test_inbox_skips_file_that_is_still_growing(tmp_path):
    w, db = make_inbox(tmp_path)
    make_xlsx(tmp_path / "in" / "r1.xlsx", [good("M001", datetime(2026, 12, 1, 8, 0))])

    def grow(_):
        with open(tmp_path / "in" / "r1.xlsx", "ab") as f:
            f.write(b"0")
    assert w.poll(settle=0, sleep=grow) == 0
    assert (tmp_path / "in" / "r1.xlsx").exists() and readings_count(db) == 0


def test_inbox_keeps_file_when_database_is_unavailable_then_gives_up(tmp_path):
    w, db = make_inbox(tmp_path)
    make_xlsx(tmp_path / "in" / "r1.xlsx", [good("M001", datetime(2026, 12, 1, 8, 0))])

    def broken():
        raise FileNotFoundError("базы нет")
    w.connect_fn = broken
    for _ in range(InboxWatcher.MAX_ATTEMPTS - 1):
        assert w.poll(**NOSLEEP) == 0
        assert (tmp_path / "in" / "r1.xlsx").exists()            # ждёт своей очереди
    w.poll(**NOSLEEP)
    assert not (tmp_path / "in" / "r1.xlsx").exists()
    assert len(list((tmp_path / "bad").glob("*_r1.xlsx"))) == 1  # после 5 попыток уходит в failed/


def test_inbox_recovers_after_database_returns(tmp_path):
    w, db = make_inbox(tmp_path)
    make_xlsx(tmp_path / "in" / "r1.xlsx", [good("M001", datetime(2026, 12, 1, 8, 0))])
    good_connect = w.connect_fn

    def broken():
        raise FileNotFoundError("базы нет")
    w.connect_fn = broken
    assert w.poll(**NOSLEEP) == 0
    w.connect_fn = good_connect
    assert w.poll(**NOSLEEP) == 1
    assert readings_count(db) == 1


# ---------- полная выгрузка данных в Excel ----------

def test_export_full_has_three_sheets_with_data(tmp_path):
    conn = make_conn(tmp_path)
    bad = good("M002", datetime(2026, 12, 1, 8, 0))
    bad[4] += 1
    make_xlsx(tmp_path / "r.xlsx", [good("M001", datetime(2026, 12, 1, 8, 0), value=100.0, power=1.5), bad])
    ingest_file(conn, tmp_path / "r.xlsx")
    out = tmp_path / "all.xlsx"
    meters = conn.execute("SELECT COUNT(*) FROM meter").fetchone()[0]
    assert export_full(conn, out) == (meters, 1, 1)
    wb = load_workbook(out)
    assert wb.sheetnames == ["Сводка", "Показания", "Отклонённые"]
    readings = list(wb["Показания"].iter_rows(values_only=True))
    assert readings[0][0] == "Код прибора" and readings[1][:4] == ("M001", "2026-12-01T08:00:00", 100.0, 1.5)
    rejected = list(wb["Отклонённые"].iter_rows(values_only=True))
    assert rejected[1][0] == "M002" and rejected[1][2].startswith("checksum")


def test_export_full_works_on_empty_tables(tmp_path):
    conn = make_conn(tmp_path)
    out = tmp_path / "all.xlsx"
    meters = conn.execute("SELECT COUNT(*) FROM meter").fetchone()[0]
    assert export_full(conn, out) == (meters, 0, 0)
    assert len(list(load_workbook(out)["Показания"].iter_rows(values_only=True))) == 1   # только заголовок


def test_inbox_updates_full_export_file(tmp_path):
    w, db = make_inbox(tmp_path)
    w.full_path = tmp_path / "all.xlsx"
    make_xlsx(tmp_path / "in" / "r1.xlsx", [good("M001", datetime(2026, 12, 1, 8, 0))])
    assert w.poll(**NOSLEEP) == 1
    assert len(list(load_workbook(tmp_path / "all.xlsx")["Показания"].iter_rows(values_only=True))) == 2


# ---------- ошибки из отзыва: часовой пояс, inf/nan, уменьшение показаний ----------

def test_timezone_in_time_does_not_crash(tmp_path):
    conn = make_conn(tmp_path)
    t1, t2 = datetime(2026, 12, 1, 8, 0), datetime(2026, 12, 1, 8, 30)
    rows = [
        # время строкой с поясом, как в отзыве; контрольная сумма считается по времени без пояса
        ["M001", "2026-12-01T08:00:00+03:00", 100.0, 1.5, calc_checksum("M001", t1, 100.0, 1.5)],
        ["M001", "2026-12-01T08:30:00Z", 101.0, 1.5, calc_checksum("M001", t2, 101.0, 1.5)],
        good("M001", datetime(2026, 12, 1, 9, 0), value=102.0),
    ]
    make_xlsx(tmp_path / "r.xlsx", rows)
    assert ingest_file(conn, tmp_path / "r.xlsx") == (3, 0)


def test_inf_and_nan_rows_are_rejected_and_file_is_processed(tmp_path):
    conn = make_conn(tmp_path)
    t1, t2, t3 = (datetime(2026, 12, 1, 8, 0), datetime(2026, 12, 1, 8, 30), datetime(2026, 12, 1, 9, 0))
    make_xlsx(tmp_path / "r.xlsx", [
        ["M001", t1, "inf", 1.5, 1],
        ["M001", t1, 100.0, "nan", 1],
        ["M001", t2, 100.0, 1.5, "inf"],
        good("M001", t3),
    ])
    ok, bad = ingest_file(conn, tmp_path / "r.xlsx")
    assert (ok, bad) == (1, 3)
    reasons = [r[0] for r in conn.execute("SELECT reason FROM rejected")]
    assert all(r.startswith(("range", "format")) for r in reasons)


def test_value_decrease_goes_to_rejected(tmp_path):
    conn = make_conn(tmp_path)
    t1, t2, t3 = (datetime(2026, 12, 1, 8, 0), datetime(2026, 12, 1, 8, 30), datetime(2026, 12, 1, 9, 0))
    make_xlsx(tmp_path / "r.xlsx", [
        good("M001", t1, value=500.0),
        good("M001", t2, value=100.0),      # было 500, стало 100
        good("M001", t3, value=500.0),      # равное показание допустимо
    ])
    assert ingest_file(conn, tmp_path / "r.xlsx") == (2, 1)
    reason = conn.execute("SELECT reason FROM rejected").fetchone()[0]
    assert reason.startswith("range") and "уменьш" in reason


# ---------- трассировка (журнал обработки) ----------

def test_trace_records_file_row_checks_and_outcome(tmp_path):
    conn = make_conn(tmp_path)
    t1, t2 = datetime(2026, 12, 1, 8, 0), datetime(2026, 12, 1, 8, 30)
    bad_sum = good("M001", t2)
    bad_sum[4] += 1
    make_xlsx(tmp_path / "pokazaniya.xlsx", [good("M001", t1), bad_sum, good("M999", t1)])
    ingest_file(conn, tmp_path / "pokazaniya.xlsx")
    rows = conn.execute(
        "SELECT source_file, row_no, meter_id, check_meter, check_range, check_checksum, check_time,"
        " outcome, reason, logged_at FROM trace ORDER BY id").fetchall()
    assert len(rows) == 3
    assert all(r[0] == "pokazaniya.xlsx" and r[9] for r in rows)       # файл и время обработки
    assert [r[1] for r in rows] == [2, 3, 4]                           # номера строк в файле
    assert rows[0][3:8] == ("ok", "ok", "ok", "ok", "accepted")
    assert rows[1][3:8] == ("ok", "ok", "fail", "ok", "rejected") and rows[1][8].startswith("checksum")
    assert rows[2][3] == "fail" and rows[2][4] == "-" and rows[2][7] == "rejected"   # проверки не запускались


def test_trace_logs_format_error_and_matches_counts(tmp_path):
    conn = make_conn(tmp_path)
    make_xlsx(tmp_path / "r.xlsx", [["M001", "не время", 1, 1, 1], good("M001", datetime(2026, 12, 1, 8, 0))])
    ok, bad = ingest_file(conn, tmp_path / "r.xlsx")
    n_acc = conn.execute("SELECT COUNT(*) FROM trace WHERE outcome = 'accepted'").fetchone()[0]
    n_rej = conn.execute("SELECT COUNT(*) FROM trace WHERE outcome = 'rejected'").fetchone()[0]
    assert (n_acc, n_rej) == (ok, bad) == (1, 1)
    assert conn.execute("SELECT check_format FROM trace WHERE outcome = 'rejected'").fetchone()[0] == "fail"


def test_trace_command_prints_log(tmp_path, capsys, monkeypatch):
    from app.main import main
    make_conn(tmp_path).close()          # чистая копия базы: tmp_path/test.db
    monkeypatch.setenv("DB_PATH", str(tmp_path / "test.db"))
    make_xlsx(tmp_path / "r.xlsx", [good("M001", datetime(2026, 12, 1, 8, 0))])
    assert main(["ingest", "--file", str(tmp_path / "r.xlsx")]) == 0
    assert main(["trace", "--file", str(tmp_path / "r.xlsx")]) == 0
    out = capsys.readouterr().out
    assert "r.xlsx:2" in out and "accepted" in out


def test_duplicate_record_is_rejected(tmp_path):
    conn = make_conn(tmp_path)
    t1 = datetime(2026, 12, 1, 8, 0)
    make_xlsx(tmp_path / "r.xlsx", [good("M001", t1), good("M001", t1)])
    assert ingest_file(conn, tmp_path / "r.xlsx") == (1, 1)
    assert conn.execute("SELECT COUNT(*) FROM reading").fetchone()[0] == 1
    assert conn.execute("SELECT reason FROM rejected").fetchone()[0].startswith("time")


def test_empty_file_gives_zero_counts(tmp_path):
    conn = make_conn(tmp_path)
    make_xlsx(tmp_path / "empty.xlsx", [])
    assert ingest_file(conn, tmp_path / "empty.xlsx") == (0, 0)
    assert conn.execute("SELECT COUNT(*) FROM trace").fetchone()[0] == 0


def test_ingest_missing_file_returns_error_code(tmp_path, monkeypatch, capsys):
    from app.main import main
    make_conn(tmp_path).close()
    monkeypatch.setenv("DB_PATH", str(tmp_path / "test.db"))
    assert main(["ingest", "--file", str(tmp_path / "net_takogo.xlsx")]) == 1
    assert "net_takogo.xlsx" in capsys.readouterr().out
