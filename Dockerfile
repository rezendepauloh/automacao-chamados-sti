# ==============================================================================
# Dockerfile - Sistema Bancada (Ambiente WSL / Linux Padrão com uv)
# ==============================================================================

FROM python:3.11-slim

ARG APP_VERSION=dev
LABEL org.opencontainers.image.version="${APP_VERSION}"

# Instala o gerenciador de pacotes ultrarrápido uv (binários oficiais estáticos em Rust)
COPY --from=ghcr.io/astral-sh/uv:0.13.9 /uv /uvx /bin/

# Variáveis de ambiente para comportamento limpo do Python, uv e bypass de inspeção SSL corporativa
ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    DEBIAN_FRONTEND=noninteractive \
    TZ=America/Campo_Grande \
    UV_COMPILE_BYTECODE=1 \
    UV_LINK_MODE=copy \
    UV_PYTHON_DOWNLOADS=never \
    UV_HTTP_TIMEOUT=120 \
    UV_SYSTEM_CERTS=true \
    UV_INSECURE_HOST="pypi.org pypi.python.org files.pythonhosted.org github.com github-releases.githubusercontent.com objects.githubusercontent.com release-assets.githubusercontent.com raw.githubusercontent.com github-production-release-asset-2e65be.s3.amazonaws.com github-cloud.s3.amazonaws.com" \
    UV_PROJECT_ENVIRONMENT=/opt/venv \
    VIRTUAL_ENV=/opt/venv \
    PATH="/opt/venv/bin:$PATH" \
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

# Configura arquivo global do uv para confiar nos certificados do sistema e domínios corporativos/CDNs
RUN mkdir -p /etc/uv \
    && printf 'system-certs = true\nallow-insecure-host = [\n    "pypi.org",\n    "pypi.python.org",\n    "files.pythonhosted.org",\n    "github.com",\n    "github-releases.githubusercontent.com",\n    "objects.githubusercontent.com",\n    "release-assets.githubusercontent.com",\n    "raw.githubusercontent.com",\n    "github-production-release-asset-2e65be.s3.amazonaws.com",\n    "github-cloud.s3.amazonaws.com",\n]\n' > /etc/uv/uv.toml

# Copia manifestos de dependências travadas (aproveitamento máximo do cache de camadas Docker)
COPY pyproject.toml uv.lock ./

# Instala dependências Python travadas em /opt/venv via uv com cache BuildKit
RUN --mount=type=cache,target=/root/.cache/uv \
    uv sync --frozen --no-dev --no-install-project

# Instala dependências do sistema e navegador Chromium para o Playwright (faq_scraper / citsmart / oxe)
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
