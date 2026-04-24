"""
routers/frete.py
----------------
Router FastAPI com todos os endpoints do módulo de Gerenciamento de Frete.

Padrão de endpoints:
  GET /api/logistica/frete/mensal       → dados mensais completos (todos os meses)
  GET /api/logistica/frete/mensal/dados → apenas meses com dados reais
  GET /api/logistica/kpis               → KPIs consolidados para o dashboard
  POST /api/logistica/frete/refresh     → invalida o cache e força releitura
"""

import logging
from typing import Optional

from fastapi import APIRouter, HTTPException, Query
from fastapi.responses import JSONResponse

from services.excel_service import (
    get_controle_operacional,
    get_kpis_frete,
    invalidate_cache,
)

logger = logging.getLogger(__name__)

router = APIRouter(prefix="/api/logistica", tags=["Logística - Frete"])


# -----------------------------------------------------------------------
# Modelos de resposta (inline para simplicidade)
# -----------------------------------------------------------------------

def _make_response(data: dict, status: str = "success") -> dict:
    return {"status": status, "data": data}


# -----------------------------------------------------------------------
# Endpoints
# -----------------------------------------------------------------------


@router.get(
    "/frete/mensal",
    summary="Dados mensais completos",
    description=(
        "Retorna todos os 12 meses do ano de referência com schema padronizado. "
        "Meses futuros possuem valores zerados mas mantêm os mesmos campos."
    ),
)
async def get_mensal_completo(
    apenas_dados: bool = Query(
        False,
        description="Se true, retorna apenas meses com dados reais preenchidos."
    ),
    force_refresh: bool = Query(
        False,
        description="Se true, força releitura do Excel ignorando o cache."
    ),
):
    try:
        payload = get_controle_operacional(force_refresh=force_refresh)
        chave = "mensal_com_dados" if apenas_dados else "mensal"
        return _make_response({
            "mensal": payload[chave],
            "meta": payload["meta"],
        })
    except FileNotFoundError as e:
        logger.error(str(e))
        raise HTTPException(status_code=404, detail=str(e))
    except Exception as e:
        logger.exception("Erro ao processar dados mensais de frete.")
        raise HTTPException(status_code=500, detail=f"Erro interno: {str(e)}")


@router.get(
    "/frete/mensal/dados",
    summary="Apenas meses com dados reais",
    description="Atalho para /frete/mensal?apenas_dados=true.",
)
async def get_mensal_com_dados():
    try:
        payload = get_controle_operacional()
        return _make_response({
            "mensal": payload["mensal_com_dados"],
            "meta": payload["meta"],
        })
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e))
    except Exception as e:
        logger.exception("Erro ao buscar meses com dados.")
        raise HTTPException(status_code=500, detail=f"Erro interno: {str(e)}")


@router.get(
    "/kpis",
    summary="KPIs consolidados do dashboard",
    description=(
        "Retorna os indicadores-chave de desempenho calculados a partir dos "
        "meses com dados reais: totais de faturamento, frete, pedidos, "
        "recebimento, inclusão de serviços e notas faturadas, além dos "
        "dados do último mês disponível."
    ),
)
async def get_kpis():
    try:
        kpis = get_kpis_frete()
        return _make_response(kpis)
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e))
    except Exception as e:
        logger.exception("Erro ao calcular KPIs.")
        raise HTTPException(status_code=500, detail=f"Erro interno: {str(e)}")


@router.get(
    "/faturamento",
    summary="Evolução do faturamento mensal",
    description="Retorna série temporal de faturamento e despesa de frete para gráficos.",
)
async def get_faturamento():
    try:
        payload = get_controle_operacional()
        series = [
            {
                "mes":            m["mes"],
                "faturamento":    m["faturamento"],
                "despesa_frete":  m["despesa_frete"],
                "percentual_frete": m["percentual_frete"],
            }
            for m in payload["mensal_com_dados"]
        ]
        return _make_response({"series": series, "meta": payload["meta"]})
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e))
    except Exception as e:
        logger.exception("Erro ao buscar séries de faturamento.")
        raise HTTPException(status_code=500, detail=f"Erro interno: {str(e)}")


@router.get(
    "/recebimentos",
    summary="Dados de recebimento e inclusão de serviços",
    description=(
        "Retorna dados operacionais mensais: caixas recebidas, "
        "itens de inclusão de serviços, pedidos entregues e notas faturadas."
    ),
)
async def get_recebimentos():
    try:
        payload = get_controle_operacional()
        series = [
            {
                "mes":                 m["mes"],
                "recebimento_caixas":  m["recebimento_caixas"],
                "inclusao_servicos":   m["inclusao_servicos"],
                "pedidos_entregues":   m["pedidos_entregues"],
                "notas_faturadas":     m["notas_faturadas"],
            }
            for m in payload["mensal_com_dados"]
        ]
        return _make_response({"series": series, "meta": payload["meta"]})
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e))
    except Exception as e:
        logger.exception("Erro ao buscar recebimentos.")
        raise HTTPException(status_code=500, detail=f"Erro interno: {str(e)}")


@router.get(
    "/transportadoras",
    summary="Dados de transportadoras (placeholder)",
    description=(
        "Endpoint reservado para dados por transportadora. "
        "Será populado quando a aba correspondente for identificada no Excel."
    ),
)
async def get_transportadoras():
    return _make_response({
        "transportadoras": [],
        "aviso": "Dados de transportadoras ainda não disponíveis nesta fonte de dados.",
    })


@router.post(
    "/frete/refresh",
    summary="Invalida o cache e força releitura do Excel",
    description=(
        "Use após atualizar o arquivo Excel manualmente para garantir que "
        "o dashboard reflita os dados mais recentes sem reiniciar o servidor."
    ),
)
async def refresh_cache():
    try:
        invalidate_cache()
        # Pré-carrega já com os dados novos
        payload = get_controle_operacional(force_refresh=True)
        return _make_response({
            "mensagem": "Cache invalidado e dados recarregados com sucesso.",
            "meta": payload["meta"],
        })
    except Exception as e:
        logger.exception("Erro ao atualizar cache.")
        raise HTTPException(status_code=500, detail=f"Erro ao recarregar dados: {str(e)}")
