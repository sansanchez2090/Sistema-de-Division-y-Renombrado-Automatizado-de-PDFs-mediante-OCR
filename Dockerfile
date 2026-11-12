# Usar una imagen oficial de Python ligera basada en Debian
FROM python:3.10-slim

# Instalar dependencias del sistema operativo (Tesseract OCR, idioma español y Poppler)
RUN apt-get update && apt-get install -y --no-install-recommends \
    tesseract-ocr \
    tesseract-ocr-spa \
    poppler-utils \
    build-essential \
    && apt-get clean \
    && rm -rf /var/lib/apt/lists/*

# Establecer el directorio de trabajo dentro del contenedor
WORKDIR /app

# Copiar e instalar las dependencias de Python primero (optimiza el caché de Docker)
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Copiar todo el código del proyecto (src/, app.py, logo, etc.) al contenedor
COPY . .

# Exponer el puerto estándar de Streamlit
EXPOSE 8501

# Configurar variables de entorno para que Streamlit corra sin bloqueos en contenedores
ENV STREAMLIT_SERVER_PORT=8501
ENV STREAMLIT_SERVER_ADDRESS=0.0.0.0
ENV STREAMLIT_SERVER_HEADLESS=true

# Comando para arrancar la aplicación Streamlit
CMD ["streamlit", "run", "app.py"]