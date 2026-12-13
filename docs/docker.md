# Docker: автоматическая работа проекта

Контейнер `worker` работает в фоне и сам запускает процессы Python. Вручную ничего запускать не нужно.

## Как всё работает вместе

```mermaid
flowchart LR
    A["1С: запись прибора"] --> B["exchange/meters_1c.xlsx"]
    B --> C{{"контейнер worker: serve"}}
    D["exchange/incoming/*.xlsx показания"] --> C
    C --> E[("db/ASKUA.db")]
    C --> F["exchange/svodka_dlya_1c.xlsx"]
    C --> G["exchange/dannye_askua.xlsx"]
    C --> H["exchange/processed/ принятые файлы"]
    C --> I["exchange/failed/ нечитаемые файлы"]
    F --> J["1С: Обновить сводку"]
```

Раз в 3 секунды контейнер проверяет:

1. **Справочник из 1С.** Если `exchange\meters_1c.xlsx` изменился, приборы добавляются или обновляются в базе.
2. **Показания.** Каждый новый `.xlsx` в `exchange\incoming\` проверяется по правилам, принятые записи идут в `reading`, отклонённые
   в `rejected`, файл переезжает в `exchange\processed\` (или в `exchange\failed\`, если он не читается).

После каждого действия обновляются `exchange\svodka_dlya_1c.xlsx` (для 1С) и `exchange\dannye_askua.xlsx` (все данные: сводка, показания, отклонённые).

ODBC-драйвер и сама 1С в контейнер не входят: контейнер Linux, обмен идёт только через файлы. Папки `db` и `exchange`
подключены как тома, поэтому база и файлы остаются на вашем компьютере и видны 1С и DB Browser.

## Этап A. Установка Docker Desktop (один раз)

1. Скачайте Docker Desktop для Windows с https://www.docker.com/products/docker-desktop/ и установите. Оставьте включённым **WSL 2** (по умолчанию).
2. Перезагрузите компьютер, если установщик попросит. Запустите Docker Desktop и дождитесь значка «Docker is running».
3. Включите автозапуск: **Settings → General → Start Docker Desktop when you sign in**.
4. Проверьте в терминале:

```
docker --version
docker compose version
```

Если пишет про виртуализацию, включите её в BIOS (Intel VT-x / AMD-V) и установите обновление WSL: `wsl --update`.

## Этап B. Первый запуск

В папке проекта (`ASKUA`):

```
docker compose up -d --build
```

Первая сборка занимает 1–3 минуты (скачивается образ Python). Затем:

```
docker compose ps         # в колонке STATUS должно быть Up ... (healthy)
docker compose logs -f    # что делает контейнер (выход: Ctrl+C, контейнер продолжает работать)
```

## Этап C. Проверка

1. Скопируйте `exchange\readings_sample.xlsx` в папку `exchange\incoming\`.
2. Через несколько секунд в логе появится `readings_sample.xlsx: принято 7, отклонено 6`, файл переедет в `exchange\processed\`.
3. В `exchange` появятся `svodka_dlya_1c.xlsx` и `dannye_askua.xlsx` (откройте в Excel: три листа).
4. В 1С запишите прибор `M006`: в логе появится строка про справочник, а в DB Browser в таблице `meter` новая запись.
5. В обработке 1С нажмите **Обновить сводку**.

Повторно положить в `incoming` тот же файл бессмысленно: все его строки будут отклонены правилом `time` (такие показания уже есть).

## Повседневная работа

| Что нужно | Команда |
|---|---|
| посмотреть, работает ли | `docker compose ps` |
| смотреть логи | `docker compose logs -f` |
| перезапустить | `docker compose restart` |
| остановить | `docker compose down` |
| запустить снова | `docker compose up -d` |
| после изменения кода | `docker compose up -d --build` |
| тесты в контейнере | `docker compose run --rm worker pytest -v` |

Сам по себе контейнер стартует вместе с Docker Desktop (в `docker-compose.yml` стоит `restart: unless-stopped`).
После `docker compose down` его нужно запустить заново командой `docker compose up -d`.

## Правила, чтобы ничего не ломалось

| Что | Почему |
|---|---|
| закрывайте DB Browser с несохранёнными изменениями (Write Changes) | иначе `database is locked`, контейнер повторит попытку сам |
| не запускайте `python -m app.main ingest` вручную, пока работает контейнер | базу должен писать один процесс |
| не включайте режим WAL в SQLite | он не работает через общую папку Windows и контейнера |
| `TZ` в `docker-compose.yml` | сейчас `Europe/Helsinki`; проверка «время не из будущего» сравнивает с часами контейнера, поставьте свой пояс (например, `Europe/Moscow`) |
| `git status` покажет `db/ASKUA.db` изменённой | контейнер пишет в базу; чистую демо-базу для коммита возвращает `git checkout db/ASKUA.db` |

## Если что-то не работает

| Симптом | Что делать |
|---|---|
| `docker : не распознано как имя командлета` | Docker Desktop не установлен или не перезапущен терминал |
| `error during connect` / `Cannot connect to the Docker daemon` | запустите Docker Desktop и дождитесь, пока он будет «running» |
| контейнер в статусе `Restarting` | `docker compose logs worker`: там написана причина |
| в логе «База данных не найдена» | файл `db\ASKUA.db` отсутствует в папке проекта |
| после записи в 1С ничего не происходит | проверьте путь в `ПапкаОбмена()` и что файл `exchange\meters_1c.xlsx` обновляется |
| ошибка доступа к диску | Docker Desktop → Settings → Resources → File sharing: диск с проектом должен быть доступен |
