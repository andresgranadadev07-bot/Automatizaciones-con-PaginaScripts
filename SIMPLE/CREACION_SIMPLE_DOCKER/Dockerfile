FROM python:3.11-slim

# Instala dependencias del sistema
RUN apt-get update && apt-get install -y \
    wget \
    curl \
    unzip \
    gnupg \
    ca-certificates \
    software-properties-common \
    libpq-dev \
    gcc \
    python3-dev \
    fonts-liberation \
    libnss3 \
    libxss1 \
    libasound2 \
    libatk-bridge2.0-0 \
    libgtk-3-0 \
    --no-install-recommends \
    && rm -rf /var/lib/apt/lists/*

# Instala Microsoft Edge
RUN curl -fsSL https://packages.microsoft.com/keys/microsoft.asc | gpg --dearmor -o /usr/share/keyrings/microsoft-edge-keyring.gpg && \
    echo "deb [arch=amd64 signed-by=/usr/share/keyrings/microsoft-edge-keyring.gpg] https://packages.microsoft.com/repos/edge stable main" > /etc/apt/sources.list.d/microsoft-edge.list && \
    apt-get update && apt-get install -y microsoft-edge-stable

# Instala EdgeDriver (usa la versión estable si la exacta falla)
RUN sh -c 'EDGE_VERSION=$(microsoft-edge --version | awk "{print \$3}") && \
  wget -q "https://msedgedriver.azureedge.net/${EDGE_VERSION}/edgedriver_linux64.zip" -O /tmp/edgedriver.zip || \
  (wget -q "https://msedgedriver.azureedge.net/LATEST_STABLE" -O /tmp/version.txt && \
  LATEST_STABLE=$(cat /tmp/version.txt) && \
  wget -q "https://msedgedriver.azureedge.net/${LATEST_STABLE}/edgedriver_linux64.zip" -O /tmp/edgedriver.zip); \
  unzip /tmp/edgedriver.zip -d /tmp/edgedriver; \
  if [ -f /tmp/edgedriver/msedgedriver ]; then \
    mv /tmp/edgedriver/msedgedriver /usr/local/bin/msedgedriver; \
  elif [ -f /tmp/edgedriver/edgedriver_linux64/msedgedriver ]; then \
    mv /tmp/edgedriver/edgedriver_linux64/msedgedriver /usr/local/bin/msedgedriver; \
  fi; \
  chmod +x /usr/local/bin/msedgedriver; \
  ls -l /usr/local/bin/msedgedriver; \
  rm -rf /tmp/edgedriver /tmp/edgedriver.zip /tmp/version.txt'

# Instala dependencias de Python
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Copia el código de la aplicación
COPY . /app
WORKDIR /app

CMD ["python", "-u", "codigo_simple.py"]