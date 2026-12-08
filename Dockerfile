FROM python:3.11-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PYTHONUTF8=1 \
    PYTHONPATH=/app \
    PORT=3000 \
    PPT_TRIAL_JOB_DIR=/tmp/ppt-agent-jobs \
    PPT_TRIAL_RETENTION_SECONDS=3600

RUN apt-get update && apt-get install -y --no-install-recommends \
    libreoffice-impress \
    poppler-utils \
    fonts-noto-cjk \
    ffmpeg \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY requirements.txt ./
RUN pip install --no-cache-dir -r requirements.txt

COPY core ./core
COPY src ./src
COPY web ./web

RUN useradd --create-home --uid 10001 appuser \
    && mkdir -p /tmp/ppt-agent-jobs \
    && chown -R appuser:appuser /app /tmp/ppt-agent-jobs

USER appuser

EXPOSE 3000

CMD ["sh", "-c", "exec uvicorn web.app:app --host 0.0.0.0 --port ${PORT:-3000}"]
