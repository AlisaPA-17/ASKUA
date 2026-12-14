"""Подключение приложения к базе данных ASKUA (SQLite).

Файл базы лежит в проекте: db/ASKUA.db (создан в DB Browser for SQLite).
Другой путь можно задать переменной окружения DB_PATH.
"""
import os
import sqlite3
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_DB = ROOT / "db" / "ASKUA.db"


def db_path() -> str:
    return os.getenv("DB_PATH", str(DEFAULT_DB))


TRACE_SQL = """
CREATE TABLE IF NOT EXISTS trace (
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    logged_at    TEXT NOT NULL DEFAULT (datetime('now', 'localtime')),
    source_file  TEXT NOT NULL,
    row_no       INTEGER,
    meter_id     TEXT,
    ts           TEXT,
    check_format TEXT NOT NULL,
    check_meter  TEXT NOT NULL,
    check_range  TEXT NOT NULL,
    check_checksum TEXT NOT NULL,
    check_time   TEXT NOT NULL,
    outcome      TEXT NOT NULL CHECK (outcome IN ('accepted', 'rejected')),
    reason       TEXT
);
CREATE INDEX IF NOT EXISTS ix_trace_source ON trace(source_file);
"""


def ensure_trace(conn: sqlite3.Connection) -> None:
    """Журнал обработки (трассировка): создаётся автоматически, если его ещё нет в базе."""
    conn.executescript(TRACE_SQL)


def connect(path: str = None) -> sqlite3.Connection:
    """Открывает существующую базу. Если файла нет, объясняет, куда его положить."""
    path = path or db_path()
    if not Path(path).is_file():
        raise FileNotFoundError(
            f"База данных не найдена: {path}\n"
            "Положите файл ASKUA.db (созданный в DB Browser) в папку db проекта."
        )
    conn = sqlite3.connect(path)
    conn.execute("PRAGMA foreign_keys = ON")
    ensure_trace(conn)
    return conn


def table_counts(conn: sqlite3.Connection) -> dict:
    """Число строк в таблицах - для проверки подключения."""
    return {t: conn.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]
            for t in ("meter", "reading", "rejected", "trace")}
