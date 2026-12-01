FROM python:3.13-slim-bookworm
ENV PYTHONDONTWRITEBYTECODE=1 PYTHONUNBUFFERED=1 ATLAS_DATA_DIR=/data \
    ATLAS_CHROMIUM=/usr/bin/chromium ATLAS_CHROMIUM_NO_SANDBOX=true
RUN apt-get update && apt-get install -y --no-install-recommends \
    chromium fonts-dejavu-core ca-certificates tzdata \
    && rm -rf /var/lib/apt/lists/* \
    && groupadd --gid 10001 atlas && useradd --uid 10001 --gid atlas --no-create-home atlas
WORKDIR /app
COPY ubuntu_server/requirements.txt /app/requirements.txt
RUN pip install --no-cache-dir -r requirements.txt
COPY ubuntu_server/ /app/ubuntu_server/
COPY fonts/ /app/fonts/
COPY index.html app.js project-notes.js pdf-export.js server-access.js server-access.css style.css theme.css login.html login.css login.js /app/
USER 10001:10001
EXPOSE 8080
HEALTHCHECK --interval=30s --timeout=5s --start-period=15s --retries=3 \
    CMD python -c "import urllib.request; urllib.request.urlopen('http://127.0.0.1:8080/healthz', timeout=3)"
CMD ["gunicorn", "--no-control-socket", "--bind", "0.0.0.0:8080", "--workers", "1", "--threads", "4", "--timeout", "120", "--access-logfile", "-", "--error-logfile", "-", "ubuntu_server.app:create_app()"]
