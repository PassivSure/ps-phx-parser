# ps-phx-parser as a Cloudflare Container (see cloudflare/README.md).
# Mirrors the Heroku build: Python 3.13 (.python-version) and `uv sync --locked
# --no-dev`, the same install CI checks with `uv lock --check`.
FROM python:3.13-slim

COPY --from=ghcr.io/astral-sh/uv:0.9 /uv /usr/local/bin/uv

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    UV_COMPILE_BYTECODE=1 \
    UV_LINK_MODE=copy \
    PATH="/app/.venv/bin:$PATH" \
    PORT=8000

WORKDIR /app
COPY pyproject.toml uv.lock .python-version ./
RUN uv sync --locked --no-dev --no-install-project

# app/main.py reads pyproject.toml at import for its version string, so it is
# copied above and must stay in the image.
COPY app ./app

EXPOSE 8000
# --workers 1 is load-bearing: job state is an in-process dict (app/jobs.py).
CMD ["sh", "-c", "exec uvicorn app.main:app --host 0.0.0.0 --port ${PORT} --workers 1"]
