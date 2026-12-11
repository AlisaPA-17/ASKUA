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
    return conn


def table_counts(conn: sqlite3.Connection) -> dict:
    """Число строк в таблицах - для проверки подключения."""
    return {t: conn.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]
            for t in ("meter", "reading", "rejected")}
