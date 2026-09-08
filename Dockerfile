FROM python:3.12-slim

WORKDIR /app

# Instalar dependências do sistema para acesso a compartilhamentos de rede (SMB/CIFS)
RUN apt-get update && \
    apt-get install -y --no-install-recommends cifs-utils && \
    rm -rf /var/lib/apt/lists/*

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY app.py .

EXPOSE 8000

HEALTHCHECK --interval=15s --timeout=5s --start-period=10s --retries=3 \
    CMD python -c "import urllib.request; urllib.request.urlopen('http://localhost:8000/health', timeout=3)" || exit 1

CMD ["uvicorn", "app:app", "--host", "0.0.0.0", "--port", "8000"]
