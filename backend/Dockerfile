# syntax=docker/dockerfile:1.7
FROM python:3.13-slim-trixie

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PIP_NO_CACHE_DIR=1 \
    HOME=/home/jbr \
    JBR_TEMP_ROOT=/data/jobs \
    SAL_USE_VCLPLUGIN=svp \
    LANG=C.UTF-8 \
    LC_ALL=C.UTF-8

RUN apt-get update \
    && apt-get install -y --no-install-recommends \
        libreoffice-calc \
        libreoffice-common \
        fonts-liberation \
        fonts-crosextra-carlito \
        fonts-crosextra-caladea \
        fonts-dejavu-core \
        ca-certificates \
    && rm -rf /var/lib/apt/lists/*

RUN groupadd --gid 10001 jbr \
    && useradd --uid 10001 --gid jbr --create-home --shell /usr/sbin/nologin jbr \
    && mkdir -p /data/jobs \
    && chown -R jbr:jbr /data/jobs /home/jbr

WORKDIR /app
COPY requirements.txt ./
RUN pip install --no-cache-dir --disable-pip-version-check -r requirements.txt
# Source files may be mode 0600 on the host; the app runs as the jbr user.
COPY --chown=jbr:jbr app ./app

USER jbr
EXPOSE 8528

HEALTHCHECK --interval=30s --timeout=5s --start-period=30s --retries=3 CMD ["python", "-m", "app.healthcheck"]

CMD ["uvicorn", "app.main:app", "--host", "0.0.0.0", "--port", "8528", "--workers", "1", "--proxy-headers", "--forwarded-allow-ips", "*", "--timeout-keep-alive", "75"]
