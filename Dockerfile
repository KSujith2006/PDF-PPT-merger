FROM python:3.13-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1

RUN apt-get update \
    && apt-get install -y --no-install-recommends libreoffice-impress \
    && useradd --system --uid 10001 --create-home slidejoin \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY --chown=slidejoin:slidejoin . .

EXPOSE 10000

USER slidejoin

CMD ["sh", "-c", "exec gunicorn app:app --workers 1 --threads 1 --timeout 300 --graceful-timeout 30 --bind 0.0.0.0:${PORT:-10000}"]
