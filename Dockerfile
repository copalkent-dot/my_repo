# Bot + LibreOffice in one image: the conversion engine is a native app, so it
# has to be installed inside the container, not pip-installed like a library.
FROM python:3.13-slim

ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    HOME=/tmp

# Only the three LibreOffice modules the bot can convert, plus fonts: without
# them PDF exports fall back to unreadable glyphs. ca-certificates is needed for
# the HTTPS calls to Telegram.
RUN apt-get update \
    && apt-get install -y --no-install-recommends \
        libreoffice-writer \
        libreoffice-calc \
        libreoffice-impress \
        fonts-dejavu-core \
        fonts-liberation \
        ca-certificates \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY . .

# Long polling, so there is no port to expose.
CMD ["python", "bot.py"]
