FROM python:3.11-slim

# poppler-utils: pdftotext, para leer pólizas en PDF.
# tesseract-ocr + tesseract-ocr-spa: OCR en español, para leer fotos de la tarjeta verde.
RUN apt-get update \
    && apt-get install -y --no-install-recommends poppler-utils tesseract-ocr tesseract-ocr-spa \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /srv

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY app ./app
COPY template.xlsx ./template.xlsx

ENV TEMPLATE_PATH=/srv/template.xlsx
ENV ALLOWED_ORIGINS=*

EXPOSE 8000
CMD ["uvicorn", "app.main:app", "--host", "0.0.0.0", "--port", "8000"]
