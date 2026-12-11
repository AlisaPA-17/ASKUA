# Сервис приёма и валидации показаний АСКУЭ

Сервис принимает показания приборов учёта электроэнергии из файлов Excel и проверяет каждую запись по трём группам правил:
диапазон значений, контрольная сумма, согласованность по времени. Принятые записи сохраняются в базу SQLite `ASKUA`,
отклонённые попадают в отдельную таблицу с причиной. Справочник приборов ведётся в 1С и передаётся файлами Excel,
сводка и все данные выгружаются в Excel. В Docker всё работает автоматически.

## Слои

| Слой | Где в коде |
|---|---|
| Вход | `app/main.py`: команда `ingest`, папка `exchange/incoming` |
| Проверка | `app/validate.py` |
| Расчёт | представление `v_meter_summary` и запрос `REASONS_SQL` |
| Хранение | `db/ASKUA.db` |
| Отчёт | `report`, `export1c`, файлы `svodka_dlya_1c.xlsx` и `dannye_askua.xlsx` |
| Интеграция с 1С | `1c/` (код конфигурации), `exchange/` (файлы обмена) |
| Автоматизация | `Dockerfile`, `docker-compose.yml`, команда `serve` |
| Тесты | `tests/` |

## Быстрый старт (Docker)

```
docker compose up -d --build
docker compose logs -f
```

Положите `exchange/readings_sample.xlsx` в `exchange/incoming/`: через несколько секунд в логе появится «принято 7, отклонено 6».
Подробности и проверка: `docs/docker.md`.

## Запуск без Docker

```
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python -m app.main status
python -m app.main ingest
python -m app.main report
python -m pytest -v
```

Все команды: `python -m app.main --help`.

## Документация

| Файл | О чём |
|---|---|
| `docs/1c.md` | настройка 1С: справочник, форма, выгрузка в Excel |
| `docs/docker.md` | как запустить и проверить контейнер |
| `docs/exchange.md` | формат файлов обмена и схема |
| `docs/db.md` | схема базы данных и запросы |
| `docs/rules.md` | правила проверки |
