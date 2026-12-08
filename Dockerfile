FROM python:3.11-slim AS python-wheels

RUN apt-get update && apt-get install -y --no-install-recommends \
    build-essential \
    libcairo2-dev \
    libffi-dev \
    pkg-config \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /build
COPY requirements.txt ./
RUN pip wheel --no-cache-dir --wheel-dir /wheels -r requirements.txt


FROM python:3.11-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PYTHONUTF8=1 \
    PYTHONPATH=/app \
    PORT=3000 \
    PPT_TRIAL_JOB_DIR=/tmp/ppt-agent-jobs \
    PPT_TEMPLATE_DIR=/tmp/ppt-agent-templates \
    PPT_TRIAL_RETENTION_SECONDS=3600

RUN apt-get update && apt-get install -y --no-install-recommends \
    libreoffice-impress \
    poppler-utils \
    fonts-noto-cjk \
    libcairo2 \
    ffmpeg \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY --from=python-wheels /wheels /wheels
RUN pip install --no-cache-dir /wheels/* \
    && rm -rf /wheels

COPY core ./core
COPY src ./src
COPY web ./web
COPY assets ./assets

RUN useradd --create-home --uid 10001 appuser \
    && mkdir -p /tmp/ppt-agent-jobs /tmp/ppt-agent-templates \
    && chown -R appuser:appuser /app /tmp/ppt-agent-jobs /tmp/ppt-agent-templates

USER appuser

EXPOSE 3000

CMD ["sh", "-c", "exec uvicorn web.app:app --host 0.0.0.0 --port ${PORT:-3000}"]
