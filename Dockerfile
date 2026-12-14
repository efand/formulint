# formulint MCP server (stdio).
#   docker build -t formulint .
#   docker run --rm -i -v "$PWD:/data:ro" formulint      # then pass paths like /data/book.xlsx
FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PIP_NO_CACHE_DIR=1 \
    PIP_DISABLE_PIP_VERSION_CHECK=1

WORKDIR /app
COPY pyproject.toml README.md LICENSE ./
COPY src ./src
RUN pip install . && useradd --create-home --uid 10001 app

USER app
WORKDIR /data
ENTRYPOINT ["formulint", "mcp"]
