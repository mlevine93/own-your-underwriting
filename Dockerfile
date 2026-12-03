FROM python:3.12-slim
WORKDIR /app
COPY pyproject.toml README.md LICENSE ./
COPY oyu ./oyu
RUN pip install --no-cache-dir . \
    && useradd --create-home --uid 10001 oyu
# Run as a regular user, not root. The app never writes uploads to disk.
USER oyu
ENV PORT=8000
EXPOSE 8000
CMD ["sh", "-c", "uvicorn oyu.web:app --host 0.0.0.0 --port ${PORT}"]
