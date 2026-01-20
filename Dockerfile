FROM python:3.11-slim

WORKDIR /app

# Hỗ trợ font/text tiếng Việt trong PDF/plumber
RUN apt-get update && apt-get install -y --no-install-recommends \
    libcairo2 libjpeg62-turbo libpng16-16 libopenjp2-7 libtiff6 \
    && rm -rf /var/lib/apt/lists/*

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY . .

CMD ["uvicorn", "webapp.main:app", "--host", "0.0.0.0", "--port", "1144"]
