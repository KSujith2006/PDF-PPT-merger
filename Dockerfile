FROM python:3.13-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    SLIDEJOIN_REQUIRE_AUTH=true

RUN apt-get update \
    && apt-get install -y --no-install-recommends libreoffice-impress \
    && useradd --system --uid 10001 --create-home slidejoin \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY requirements.lock.txt .
RUN pip install --no-cache-dir -r requirements.lock.txt

COPY --chown=slidejoin:slidejoin . .

EXPOSE 10000

USER slidejoin

CMD ["gunicorn", "--config", "gunicorn.conf.py", "app:app"]
