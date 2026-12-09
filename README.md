# Сервис приёма и валидации показаний АСКУЭ

Сервис принимает показания приборов учёта электроэнергии из файла Excel и проверяет каждую запись по трём группам правил:
диапазон значений, контрольная сумма, согласованность по времени. Принятые записи сохраняются в базу SQLite `ASKUA`,
отклонённые попадают в отдельную таблицу с причиной. Справочник приборов и сводка передаются в 1С файлами Excel.

## Слои

| Слой | Где в коде |
|---|---|
| Вход | `app/main.py`, команда `ingest` |
| Проверка | `app/validate.py` |
| Расчёт | представление `v_meter_summary` и запрос `REASONS_SQL` |
| Хранение | `db/ASKUA.db` |
| Отчёт | команды `report`, `export1c` |
| Тесты | `tests/` |

## База данных

База `ASKUA` создана в DB Browser for SQLite и лежит в репозитории: `db/ASKUA.db`
(таблицы `meter`, `reading`, `rejected`, представление `v_meter_summary`). Описание схемы: `docs/db.md`.

## Запуск

```
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python -m app.main status
python -m app.main import1c
python -m app.main ingest
python -m app.main report
python -m app.main export1c
python -m pytest -v
```

Файлы обмена лежат в `exchange/`: `meters_1c.xlsx` (справочник приборов), `readings_sample.xlsx` (пример показаний).
Схема базы: `docs/db.md`. Правила проверки: `docs/rules.md`.
