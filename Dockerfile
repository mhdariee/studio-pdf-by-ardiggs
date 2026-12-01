FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    STUDIOPDF_CLOUD=1 \
    STUDIOPDF_NO_BROWSER=1 \
    PORT=8765

RUN apt-get update && apt-get install -y --no-install-recommends \
    libreoffice-writer \
    libreoffice-calc \
    libreoffice-impress \
    fonts-dejavu-core \
    fonts-liberation \
    fonts-noto-core \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY requirements.txt ./
RUN pip install --no-cache-dir pillow pypdf img2pdf

COPY app.py ./
COPY static ./static

EXPOSE 8765

CMD ["python3", "app.py"]
