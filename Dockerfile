# Sakura -> Shopify, every night at 00:00 Amman time (see crontab).
FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    TZ=Asia/Amman \
    DATA_DIR=/data

WORKDIR /app

# cron for containers: unlike Debian's cron it runs without root, hands the job
# the container's environment (.env) and writes to `docker logs`. x86-64 only:
# an ARM server needs supercronic-linux-arm64 and its checksum.
ADD --checksum=sha256:e618162b8c48b42027460defcfebf68349011c99c65e263a9965623a035be48f --chmod=755 \
    https://github.com/aptible/supercronic/releases/download/v0.2.52/supercronic-linux-amd64 \
    /usr/local/bin/supercronic

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY sync.py enrich.py sakuraAPI.py sku_aliases.json crontab ./

# Fail here, not at midnight: a module missing from COPY, a bad crontab, or no
# Amman in the time zone database (the job would quietly run on UTC).
RUN python -c "import sync; from zoneinfo import ZoneInfo; ZoneInfo('Asia/Amman')" \
    && supercronic -test /app/crontab

RUN useradd --create-home --uid 10001 app && mkdir /data && chown app:app /data
USER app
VOLUME ["/data"]

CMD ["supercronic", "/app/crontab"]
