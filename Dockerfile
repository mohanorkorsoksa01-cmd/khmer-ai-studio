# Khmer AI Studio v10.0 PRO MAX — 100% Free 24/7 Cloud Docker Image (Render.com & Hugging Face)
FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PORT=7860 \
    HOME=/home/user \
    PATH="/home/user/.local/bin:$PATH"

# Install Tesseract 5 + Khmer & English OCR + fontconfig (lean & fast for 512MB Free Cloud RAM!)
RUN apt-get update && apt-get install -y --no-install-recommends \
    tesseract-ocr \
    tesseract-ocr-khm \
    tesseract-ocr-eng \
    curl \
    libgl1 \
    libglib2.0-0 \
    fontconfig \
    && rm -rf /var/lib/apt/lists/*

RUN useradd -m -u 1000 user

WORKDIR /app

# Install lean Python deps (pytesseract uses system tesseract-ocr-khm — keeps idle RAM under 110MB!)
COPY backend/requirements.txt /app/backend/requirements.txt
RUN pip install --no-cache-dir --upgrade pip && \
    grep -v "tesserocr" /app/backend/requirements.txt > /tmp/req_cloud.txt && \
    pip install --no-cache-dir -r /tmp/req_cloud.txt

# Copy application source
COPY . /app

# Install bundled Khmer OS fonts into system font cache
RUN mkdir -p /usr/local/share/fonts/khmer && \
    cp /app/backend/fonts/*.ttf /usr/local/share/fonts/khmer/ && \
    fc-cache -fv

# Ensure writable directories for non-root user 1000
RUN mkdir -p /app/backend/tessdata /app/backend/outputs /app/backend/templates /app/backend/generated_assets && \
    chown -R 1000:1000 /app

USER 1000

EXPOSE 7860

CMD ["sh", "-c", "uvicorn backend.app.main:app --app-dir /app --host 0.0.0.0 --port ${PORT:-7860} --workers 1"]
