# syntax=docker/dockerfile:1
# BARSAN R35.3.4 — verified Railway bootstrap readiness, focused QA, user-uploaded sources only
FROM python:3.12-slim-bookworm

ARG APP_VERSION=35.3.4
LABEL org.opencontainers.image.title="Barsan AI Chatbot"
LABEL org.opencontainers.image.version="${APP_VERSION}"
LABEL barsan.build.marker="BARSAN_R35_3_4_BUILD"

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PIP_DISABLE_PIP_VERSION_CHECK=1 \
    PIP_NO_CACHE_DIR=1 \
    PORT=8080 \
    DATA_DIR=/data \
    BARSAN_RUN_UID=10001 \
    BARSAN_RUN_GID=10001

WORKDIR /app

# pyproject.toml is intentionally not a Docker input. Runtime dependencies have
# one source of truth, and every COPY source below is validated by tests.
COPY ./requirements.lock.txt ./requirements.lock.txt
RUN python -m pip install --no-cache-dir --prefer-binary --only-binary=:all: --timeout 180 --retries 12 -r ./requirements.lock.txt \
    && python -m pip check

COPY ./main.py ./ui_templates.py ./rag_engine.py ./deep_rag.py ./release_info.py ./source_quality.py ./provider_runtime.py ./runtime_guards.py ./focused_qa.py ./ops_runtime.py ./ui_components.py ./barsan_cargo.py ./barsan_location.py ./railway_start.py ./FAQ_TEMPLATE.csv ./thinking_loader.mp4 ./

RUN python -Werror -m py_compile /app/main.py /app/ui_templates.py /app/rag_engine.py /app/deep_rag.py /app/release_info.py /app/source_quality.py /app/provider_runtime.py /app/runtime_guards.py /app/focused_qa.py /app/ops_runtime.py /app/ui_components.py /app/barsan_cargo.py /app/barsan_location.py /app/railway_start.py \
    && mkdir -p /data/uploads /data/upload-sessions /data/backups \
    && chown -R 10001:10001 /app /data \
    && chmod 0700 /data /data/uploads /data/upload-sessions /data/backups \
    && echo "=== BARSAN_R35_BUILD_OK ===" \
    && echo "=== BARSAN_R35_3_4_BUILD_OK ==="


EXPOSE 8080
ENTRYPOINT ["python", "/app/railway_start.py"]
