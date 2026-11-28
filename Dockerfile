FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    DATA_DIR=/var/data

WORKDIR /app

COPY requirements.txt /app/requirements.txt
RUN pip install --no-cache-dir -r /app/requirements.txt

COPY app.py /app/app.py
COPY desktop_app.py /app/desktop_app.py

# The bundled database is a seed only, never the live database.
COPY canaan_primary_ndagga.db /app/canaan_primary_ndagga.seed.db

# Render must mount a persistent disk at /var/data.
# The database is copied from the seed ONLY on first use.
RUN mkdir -p /var/data

EXPOSE 10000

CMD ["sh", "-c", "set -eu; if [ ! -f /var/data/canaan_primary_ndagga.db ]; then echo 'No persistent database found; initializing from seed'; cp /app/canaan_primary_ndagga.seed.db /var/data/canaan_primary_ndagga.db; else echo 'Using existing persistent database; preserving all data'; fi; exec gunicorn --workers 2 --threads 4 --timeout 120 --bind 0.0.0.0:${PORT:-10000} app:app"]
