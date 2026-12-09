import shutil
from datetime import datetime

from openpyxl import Workbook, load_workbook

from app.db import connect, db_path
from app.main import export_summary, import_meters, ingest_file
from app.validate import calc_checksum


def make_conn(tmp_path):
    """Копия настоящей базы db/ASKUA.db во временной папке; показания и отказы очищены,
    справочник приборов остаётся. Основная база тестами не меняется."""
    copy = tmp_path / "test.db"
    shutil.copy(db_path(), copy)
    conn = connect(str(copy))
    conn.execute("DELETE FROM reading")
    conn.execute("DELETE FROM rejected")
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


def test_import_meters_adds_and_updates(tmp_path):
    conn = make_conn(tmp_path)
    wb = Workbook()
    ws = wb.active
    ws.append(["meter_id", "name"])
    ws.append(["M005", "Новый прибор"])
    ws.append(["M001", "Переименован"])
    wb.save(tmp_path / "m.xlsx")
    assert import_meters(conn, tmp_path / "m.xlsx") == 2
    assert conn.execute("SELECT name FROM meter WHERE meter_id='M005'").fetchone()[0] == "Новый прибор"
    assert conn.execute("SELECT name FROM meter WHERE meter_id='M001'").fetchone()[0] == "Переименован"


def test_export_summary_writes_file(tmp_path):
    conn = make_conn(tmp_path)
    make_xlsx(tmp_path / "r.xlsx", [good("M001", datetime(2026, 12, 1, 8, 0))])
    ingest_file(conn, tmp_path / "r.xlsx")
    out = tmp_path / "svodka.xlsx"
    meters = conn.execute("SELECT COUNT(*) FROM meter").fetchone()[0]
    assert export_summary(conn, out) == meters
    ws = load_workbook(out).active
    assert ws["A1"].value == "Код прибора"
    assert ws["A2"].value == "M001" and ws["C2"].value == 1


def test_summary_view_counts(tmp_path):
    conn = make_conn(tmp_path)
    bad = good("M002", datetime(2026, 12, 1, 8, 0))
    bad[4] += 1
    make_xlsx(tmp_path / "r.xlsx", [good("M001", datetime(2026, 12, 1, 8, 0)), bad])
    ingest_file(conn, tmp_path / "r.xlsx")
    rows = {r[0]: r for r in conn.execute("SELECT * FROM v_meter_summary")}
    assert rows["M001"][2:4] == (1, 0)
    assert rows["M002"][2:4] == (0, 1)
