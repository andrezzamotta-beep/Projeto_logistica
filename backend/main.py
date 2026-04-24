"""
main.py
-------
Ponto de entrada do backend FastAPI — Dashboard Logístico Criffer.

Arquitetura:
  - Nenhum endpoint acessa diretamente o Excel ou banco de dados.
  - Toda a lógica de dados passa pelos serviços em /services.
  - Os routers registram os endpoints seguindo o padrão /api/logistica/...
"""

import logging
import os
from contextlib import asynccontextmanager

from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse

from routers.frete import router as frete_router
from services.excel_service import get_controle_operacional

# -----------------------------------------------------------------------
# Logging
# -----------------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger(__name__)


# -----------------------------------------------------------------------
# Lifespan: pré-aquece o cache na inicialização
# -----------------------------------------------------------------------
@asynccontextmanager
async def lifespan(app: FastAPI):
    logger.info("🚀 Iniciando backend — pré-carregando dados do Excel...")
    try:
        data = get_controle_operacional()
        meta = data["meta"]
        logger.info(
            f"✅ Dados carregados: {meta['meses_preenchidos']} meses com dados "
            f"| Fonte: {meta['fonte']} | Aba: {meta['aba']}"
        )
    except Exception as e:
        logger.warning(f"⚠️  Não foi possível pré-carregar dados: {e}")
    yield
    logger.info("🛑 Backend encerrado.")


# -----------------------------------------------------------------------
# Aplicação FastAPI
# -----------------------------------------------------------------------
app = FastAPI(
    title="Dashboard Logístico Criffer — API",
    description=(
        "API REST backend do dashboard operacional de logística. "
        "Fornece KPIs, séries temporais de faturamento, dados de recebimentos "
        "e estatísticas de frete extraídos do arquivo Gerenciamento de Frete.xlsx."
    ),
    version="1.0.0",
    lifespan=lifespan,
    docs_url="/docs",
    redoc_url="/redoc",
)


# -----------------------------------------------------------------------
# CORS (permite acesso do frontend React)
# -----------------------------------------------------------------------
ALLOWED_ORIGINS = os.environ.get(
    "CORS_ORIGINS",
    "http://localhost:3000,http://localhost:5173,http://127.0.0.1:3000,http://127.0.0.1:5173",
).split(",")

app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# -----------------------------------------------------------------------
# Routers
# -----------------------------------------------------------------------
app.include_router(frete_router)


# -----------------------------------------------------------------------
# Endpoints utilitários
# -----------------------------------------------------------------------
@app.get("/", tags=["Health"])
async def root():
    return {
        "status": "online",
        "api": "Dashboard Logístico Criffer",
        "versao": "1.0.0",
        "docs": "/docs",
    }


@app.get("/health", tags=["Health"])
async def health_check():
    """Health check para monitoramento e orquestradores."""
    try:
        data = get_controle_operacional()
        return {
            "status": "healthy",
            "dados": {
                "meses_preenchidos": data["meta"]["meses_preenchidos"],
                "fonte": data["meta"]["fonte"],
            },
        }
    except Exception as e:
        return JSONResponse(
            status_code=503,
            content={"status": "unhealthy", "erro": str(e)},
        )
