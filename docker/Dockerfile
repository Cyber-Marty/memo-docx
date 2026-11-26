FROM debian:bookworm-slim

ENV DEBIAN_FRONTEND=noninteractive \
    LANG=C.UTF-8 \
    LC_ALL=C.UTF-8 \
    PYTHONUNBUFFERED=1 \
    VIRTUAL_ENV=/opt/venv \
    PATH="/opt/venv/bin:${PATH}"

RUN apt-get update && apt-get install -y --no-install-recommends \
    python3 \
    python3-venv \
    python3-pip \
    pandoc \
    libreoffice-writer \
    poppler-utils \
    fontconfig \
    fonts-liberation \
    fonts-noto-cjk \
    fonts-stix \
    fonts-dejavu-core \
    && rm -rf /var/lib/apt/lists/*

COPY docker/fonts-local.conf /etc/fonts/local.conf
RUN fc-cache -fv

RUN python3 -m venv "${VIRTUAL_ENV}"

WORKDIR /workspace
COPY . /workspace

RUN pip install --no-cache-dir --upgrade pip \
    && pip install --no-cache-dir -e ".[dev]"

CMD ["pytest"]
