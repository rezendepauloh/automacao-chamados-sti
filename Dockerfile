# ==============================================================================
# Dockerfile - Sistema Bancada (Ambiente WSL / Linux Padrão)
# ==============================================================================

FROM python:3.11-slim

ARG APP_VERSION=dev
LABEL org.opencontainers.image.version="${APP_VERSION}"

# Variáveis de ambiente para comportamento limpo do Python e bypass de inspeção SSL corporativa
ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    DEBIAN_FRONTEND=noninteractive \
    TZ=America/Campo_Grande \
    PIP_DEFAULT_TIMEOUT=120 \
    PIP_TRUSTED_HOST="pypi.org pypi.python.org files.pythonhosted.org github.com github-releases.githubusercontent.com objects.githubusercontent.com release-assets.githubusercontent.com raw.githubusercontent.com github-production-release-asset-2e65be.s3.amazonaws.com github-cloud.s3.amazonaws.com" \
    NODE_TLS_REJECT_UNAUTHORIZED=0

# Diretório base de trabalho da aplicação
WORKDIR /app

# Instalação de dependências do sistema operacional, certificados, codecs e PowerShell 7 (pwsh)
RUN apt-get update && apt-get install -y --no-install-recommends \
    build-essential \
    curl \
    ca-certificates \
    tzdata \
    libpq-dev \
    libicu-dev \
    ffmpeg \
    libavcodec-extra \
    && update-ca-certificates \
    && ln -snf /usr/share/zoneinfo/$TZ /etc/localtime && echo $TZ > /etc/timezone \
    && mkdir -p /opt/microsoft/powershell/7 \
    && curl -sSL https://packages.microsoft.com/debian/12/prod/pool/main/p/powershell/powershell_7.4.6-1.deb_amd64.deb -o /tmp/ps.deb \
    && dpkg-deb -x /tmp/ps.deb /tmp/ps_extracted \
    && cp -r /tmp/ps_extracted/opt/microsoft/powershell/7/* /opt/microsoft/powershell/7/ \
    && ln -sf /opt/microsoft/powershell/7/pwsh /usr/bin/pwsh \
    && rm -rf /tmp/ps.deb /tmp/ps_extracted /var/lib/apt/lists/*

# Configura arquivo global do pip para confiar nos domínios corporativos e CDNs
RUN mkdir -p /etc /root/.pip \
    && printf "[global]\ntrusted-host =\n    pypi.org\n    pypi.python.org\n    files.pythonhosted.org\n    github.com\n    github-releases.githubusercontent.com\n    objects.githubusercontent.com\n    release-assets.githubusercontent.com\n    raw.githubusercontent.com\n    github-production-release-asset-2e65be.s3.amazonaws.com\n    github-cloud.s3.amazonaws.com\n" > /etc/pip.conf \
    && cp /etc/pip.conf /root/.pip/pip.conf

# Copia arquivo de dependências
COPY requirements.txt .

# Atualiza pip e instala dependências Python com bypass de SSL corporativo
RUN pip install --no-cache-dir \
    --trusted-host pypi.org \
    --trusted-host pypi.python.org \
    --trusted-host files.pythonhosted.org \
    --trusted-host github.com \
    --trusted-host github-releases.githubusercontent.com \
    --trusted-host objects.githubusercontent.com \
    --trusted-host release-assets.githubusercontent.com \
    --trusted-host raw.githubusercontent.com \
    --trusted-host github-production-release-asset-2e65be.s3.amazonaws.com \
    --trusted-host github-cloud.s3.amazonaws.com \
    --upgrade pip \
    && pip install --no-cache-dir \
    --trusted-host pypi.org \
    --trusted-host pypi.python.org \
    --trusted-host files.pythonhosted.org \
    --trusted-host github.com \
    --trusted-host github-releases.githubusercontent.com \
    --trusted-host objects.githubusercontent.com \
    --trusted-host release-assets.githubusercontent.com \
    --trusted-host raw.githubusercontent.com \
    --trusted-host github-production-release-asset-2e65be.s3.amazonaws.com \
    --trusted-host github-cloud.s3.amazonaws.com \
    -r requirements.txt

# Instala dependências do sistema e navegador Chromium para o Playwright (faq_scraper)
RUN playwright install-deps chromium \
    && playwright install chromium

# Copia todo o código-fonte para o container
COPY . .

# Substitui o favicon estático padrão do Streamlit pelo favicon oficial da Bancada STI
RUN cp assets/favicon.png $(python -c "import streamlit, os; print(os.path.join(os.path.dirname(streamlit.__file__), 'static', 'favicon.png'))")

ARG STREAMLIT_PORT=8501
ENV STREAMLIT_PORT=${STREAMLIT_PORT}

# Expõe a porta padrão do Streamlit
EXPOSE ${STREAMLIT_PORT}

# Variáveis padrão de execução do Streamlit (Hardened)
ENV STREAMLIT_SERVER_PORT=${STREAMLIT_PORT} \
    STREAMLIT_SERVER_ADDRESS=0.0.0.0 \
    STREAMLIT_SERVER_HEADLESS=true \
    STREAMLIT_SERVER_ENABLE_XSRF_PROTECTION=true \
    STREAMLIT_SERVER_MAX_UPLOAD_SIZE=50 \
    STREAMLIT_BROWSER_GATHER_USAGE_STATS=false

# Checagem de integridade do serviço Streamlit
HEALTHCHECK --interval=10s --timeout=5s --start-period=15s --retries=3 \
    CMD curl --fail http://localhost:${STREAMLIT_PORT}/_stcore/health || exit 1

# Comando padrão de inicialização (executa o banner interativo e sobe o Streamlit)
CMD ["python", "init.py"]
