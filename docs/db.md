# База данных ASKUA (SQLite)

Файл базы: `db/ASKUA.db`, создан в DB Browser for SQLite и хранится в репозитории.
Путь можно поменять переменной окружения `DB_PATH`. Проверка подключения: `python -m app.main status`.

```mermaid
erDiagram
    meter ||--o{ reading : "имеет"
    meter {
        TEXT meter_id PK
        TEXT name
    }
    reading {
        INTEGER id PK
        TEXT meter_id FK
        TEXT ts
        REAL value_kwh
        REAL power_kw
        INTEGER checksum
    }
    trace {
        INTEGER id PK
        TEXT logged_at
        TEXT source_file
        INTEGER row_no
        TEXT meter_id
        TEXT ts
        TEXT check_format
        TEXT check_meter
        TEXT check_range
        TEXT check_checksum
        TEXT check_time
        TEXT outcome
        TEXT reason
    }
    rejected {
        INTEGER id PK
        TEXT meter_id
        TEXT ts
        TEXT raw
        TEXT reason
        TEXT created_at
    }
```

| Объект | Назначение |
|---|---|
| `meter` | справочник приборов учёта |
| `reading` | принятые показания; пара (прибор, время) уникальна |
| `rejected` | отклонённые записи и причина отказа; связи с `meter` нет, потому что прибор может быть неизвестным |
| `trace` | журнал обработки (трассировка): каждая запись файла, когда и откуда пришла, результат каждой проверки (`ok` / `fail` / `-` если не запускалась), итог `accepted` / `rejected` и причина; таблица создаётся автоматически |
| `v_meter_summary` | представление: сколько принято и отклонено по каждому прибору, максимумы |
| `ix_reading_ts`, `ix_rejected_meter` | индексы для выборок по времени и по прибору |

Причина отказа начинается с кода правила: `range`, `checksum`, `time`, `meter`, `format`.

## Запросы для отчёта

Выполняются на вкладке Execute SQL в DB Browser.

```sql
-- 1. Группировка: статистика принятых показаний по приборам
SELECT meter_id, COUNT(*) AS записей, ROUND(AVG(power_kw), 2) AS средняя_мощность_кВт, MAX(value_kwh) AS макс_показание_кВт_ч
FROM reading GROUP BY meter_id ORDER BY meter_id;

-- 2. Соединение: последние 10 принятых показаний с названием прибора
SELECT m.name, r.ts, r.value_kwh, r.power_kw
FROM reading r JOIN meter m ON m.meter_id = r.meter_id
ORDER BY r.ts DESC LIMIT 10;

-- 3. Фильтр по времени: показания за период
SELECT meter_id, ts, value_kwh FROM reading
WHERE ts BETWEEN '2026-11-30T22:00:00' AND '2026-11-30T23:00:00'
ORDER BY meter_id, ts;

-- 4. Отклонённые записи с причиной (последние сутки)
SELECT meter_id, ts, reason, created_at FROM rejected
WHERE created_at >= datetime('now', '-1 day') ORDER BY id DESC;
```

## Журнал обработки (трассировка)

Каждая строка входного файла оставляет одну запись в `trace`: время обработки (`logged_at`), файл и номер строки
(`source_file`, `row_no`), прибор и время записи, результат проверок формата, прибора, диапазона, контрольной суммы
и времени, итог и причина. Число строк `accepted` и `rejected` в журнале совпадает с `reading` и `rejected`.

```
python -m app.main trace                      # последние 50 записей
python -m app.main trace --file readings.xlsx # только один файл
python -m app.main trace --limit 200
```

Пример строки: `2026-12-14 10:15:02 | readings.xlsx:5 | M001 | 2026-12-01T08:30:00 | ok/ok/ok/fail/ok | rejected (checksum: ...)`.
