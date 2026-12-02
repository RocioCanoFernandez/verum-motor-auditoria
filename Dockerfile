# ==============================================================================
# Dockerfile - Motor de Auditoría Verum Auditores (SeviAI)
# Por qué usamos python:3.12-slim: es una imagen ligera, segura y rápida de
# compilar en Easypanel, sin dependencias de Node/TypeScript innecesarias.
# ==============================================================================
FROM python:3.12-slim

# Evitamos archivos .pyc innecesarios y aseguramos salida de logs en tiempo real
ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    TZ=Europe/Madrid

WORKDIR /app

# Instalamos las dependencias Python antes de copiar el código para aprovechar la caché de Docker
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Copiamos el código de la aplicación, las plantillas oficiales de Verum y el Lanzador Web
COPY . .

# Exponemos el puerto estándar HTTP 80 que Easypanel enruta automáticamente
EXPOSE 80

# Arrancamos FastAPI con Uvicorn (timeout amplio para procesar diarios de +100.000 filas)
CMD ["uvicorn", "main:app", "--host", "0.0.0.0", "--port", "80", "--timeout-keep-alive", "180"]
