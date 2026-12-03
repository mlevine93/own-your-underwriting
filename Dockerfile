FROM python:3.12-slim
WORKDIR /app
COPY pyproject.toml README.md LICENSE ./
COPY oyu ./oyu
RUN pip install --no-cache-dir ".[hosted]" \
    && useradd --create-home --uid 10001 oyu
# Run as a regular user, not root. The app never writes uploads to disk.
USER oyu
ENV PORT=8000
# OYU_APP picks the app: oyu.web:app (self-host, default) or oyu.hosted.app:app (accounts and billing).
ENV OYU_APP=oyu.web:app
EXPOSE 8000
# No access log: request lines can carry a one-time log-in link, and we log counts and errors only.
CMD ["sh", "-c", "uvicorn \"$OYU_APP\" --host 0.0.0.0 --port ${PORT} --no-access-log --proxy-headers"]
