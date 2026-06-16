# Portable container image for the deck-formatter web service.
# Build:  docker build -t deck-formatter .
# Run:    docker run -p 8000:8000 -e PORT=8000 \
#             -e ANTHROPIC_API_KEY=sk-ant-... -e GATE_PASSWORD=secret deck-formatter
FROM python:3.11-slim

WORKDIR /app

# Install dependencies first for better layer caching.
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Only the code the server needs.
COPY engine/ engine/
COPY web/ web/

# Honor the platform-provided $PORT (defaults to 8000 for local runs).
ENV PORT=8000
EXPOSE 8000

CMD ["sh", "-c", "uvicorn web.app:app --host 0.0.0.0 --port ${PORT:-8000}"]
