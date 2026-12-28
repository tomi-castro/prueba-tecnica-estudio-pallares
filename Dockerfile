FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    HOME=/tmp

WORKDIR /app

COPY pyproject.toml README.md main.py ./
COPY src/ ./src/

RUN pip install --no-cache-dir --upgrade pip && \
    pip install --no-cache-dir .

COPY data/ ./data/
RUN mkdir -p /app/salida /app/.cache && chmod 777 /app/salida /app/.cache

CMD ["conciliar"]
