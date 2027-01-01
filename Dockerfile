FROM python:3.11-slim

# Install LibreOffice (soffice) + Ghostscript (gs) for desktop-grade conversion & compression
RUN apt-get update && apt-get install -y --no-install-recommends \
    libreoffice \
    ghostscript \
    fonts-dejavu \
    fonts-liberation \
    fonts-noto-core \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY app.py .

# Port 7860 works directly on Hugging Face Spaces; Render overrides via $PORT
# HOME=/tmp ensures LibreOffice works cleanly under non-root Docker users
ENV PORT=7860
ENV HOME=/tmp
EXPOSE 7860

CMD ["sh", "-c", "gunicorn --bind 0.0.0.0:${PORT} --workers 2 --timeout 180 app:app"]
