FROM python:3.12-slim

# tzdata нужен, чтобы время в контейнере совпадало с вашим: проверка "время не из будущего" использует текущее время
RUN apt-get update \
    && apt-get install -y --no-install-recommends tzdata \
    && rm -rf /var/lib/apt/lists/*

ENV PYTHONUNBUFFERED=1

WORKDIR /srv

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY app ./app
COPY tests ./tests

# База (db/) и файлы обмена (exchange/) в образ не копируются: они подключаются как тома, см. docker-compose.yml
CMD ["python", "-m", "app.main", "serve"]
