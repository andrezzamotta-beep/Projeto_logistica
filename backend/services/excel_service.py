"""
excel_service.py
----------------
Serviço responsável por ler, transformar e cachear os dados do arquivo
'Gerenciamento de Frete.xlsx', aba 'Controle Operacional'.

Nenhum endpoint acessa o Excel diretamente — toda leitura passa por este serviço.

Regras aplicadas:
  - Lê apenas o primeiro bloco da planilha (linhas 0–12: cabeçalho + Jan–Dez)
  - Ignora linha TOTAL, blocos secundários e linhas vazias
  - Normaliza nomes de colunas
  - Converte valores numéricos (remove R$, %, pontos de milhar, vírgula → ponto)
  - Trata "-", None, NaN como 0
  - Recalcula % Frete sobre Faturamento sempre para garantir consistência
  - Arredonda floats para evitar imprecisão de ponto flutuante
  - Cache em memória (TTL configurável)
"""

import math
import os
import time
import logging
from datetime import datetime
from functools import lru_cache
from typing import Any, Optional

import pandas as pd

logger = logging.getLogger(__name__)

# -----------------------------------------------------------------------
# Configuração
# -----------------------------------------------------------------------
DATA_DIR = os.path.join(os.path.dirname(__file__), "..", "data")
EXCEL_FILE = os.environ.get(
    "EXCEL_FRETE_PATH",
    os.path.join(DATA_DIR, "Gerenciamento de Frete.xlsx"),
)
SHEET_NAME = "Controle Operacional"
ANO_REFERENCIA = int(os.environ.get("ANO_REFERENCIA", "2026"))

# Cache TTL em segundos (padrão: 5 minutos)
CACHE_TTL = int(os.environ.get("CACHE_TTL_SECONDS", "300"))

# -----------------------------------------------------------------------
# Cache simples em memória com TTL
# -----------------------------------------------------------------------
_cache: dict[str, Any] = {}
_cache_ts: dict[str, float] = {}


def _get_cache(key: str) -> Optional[Any]:
    if key in _cache:
        if time.time() - _cache_ts[key] < CACHE_TTL:
            return _cache[key]
        # Expirado
        del _cache[key]
        del _cache_ts[key]
    return None


def _set_cache(key: str, value: Any) -> None:
    _cache[key] = value
    _cache_ts[key] = time.time()


def invalidate_cache() -> None:
    """Invalida todo o cache manualmente (útil após upload de novo arquivo)."""
    _cache.clear()
    _cache_ts.clear()
    logger.info("Cache do ExcelService invalidado.")


# -----------------------------------------------------------------------
# Mapeamento mês PT → número
# -----------------------------------------------------------------------
MONTHS_MAP: dict[str, str] = {
    "JANEIRO":   "01",
    "FEVEREIRO": "02",
    "MARÇO":     "03",
    "ABRIL":     "04",
    "MAIO":      "05",
    "JUNHO":     "06",
    "JULHO":     "07",
    "AGOSTO":    "08",
    "SETEMBRO":  "09",
    "OUTUBRO":   "10",
    "NOVEMBRO":  "11",
    "DEZEMBRO":  "12",
}


# -----------------------------------------------------------------------
# Helpers
# -----------------------------------------------------------------------

def _clean_numeric(val: Any) -> float:
    """Converte qualquer valor bruto para float limpo."""
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return 0.0 if math.isnan(float(val)) else float(val)
    s = str(val).strip()
    if s in ("-", "", "nan", "None", "NaN"):
        return 0.0
    # Remove símbolos monetários/percentuais e normaliza decimal
    s = (
        s.replace("R$", "")
         .replace("%", "")
         .replace(".", "")
         .replace(",", ".")
         .strip()
    )
    try:
        return float(s)
    except ValueError:
        logger.warning(f"Valor não convertível para float: '{val}'")
        return 0.0


def _has_real_data(row: dict) -> bool:
    """Retorna True se o mês possuir pelo menos um campo preenchido."""
    return any([
        row["faturamento"] > 0,
        row["despesa_frete"] > 0,
        row["pedidos_entregues"] > 0,
        row["recebimento_caixas"] > 0,
        row["inclusao_servicos"] > 0,
        row["notas_faturadas"] > 0,
    ])


# -----------------------------------------------------------------------
# Leitura e transformação principal
# -----------------------------------------------------------------------

def _load_and_transform() -> dict:
    """
    Lê a aba 'Controle Operacional' e retorna os dados transformados.
    Chamada internamente — use get_controle_operacional() para aproveitar o cache.
    """
    logger.info(f"Lendo Excel: {EXCEL_FILE} | aba: {SHEET_NAME}")

    if not os.path.exists(EXCEL_FILE):
        raise FileNotFoundError(
            f"Arquivo Excel não encontrado: {EXCEL_FILE}. "
            "Verifique a variável de ambiente EXCEL_FRETE_PATH."
        )

    # Lê sem header automático — apenas o primeiro bloco (cabeçalho + 12 meses)
    df_raw = pd.read_excel(
        EXCEL_FILE,
        sheet_name=SHEET_NAME,
        header=None,
        nrows=13,  # linha 0 = header, linhas 1-12 = Jan-Dez, linha 13 = TOTAL (excluído)
    )

    # Primeira linha = cabeçalho
    header = df_raw.iloc[0].tolist()
    df = df_raw.iloc[1:].copy()
    df.columns = header
    df.reset_index(drop=True, inplace=True)

    logger.debug(f"Colunas detectadas: {header}")
    logger.debug(f"Total de linhas de dados: {len(df)}")

    result = []

    for _, row in df.iterrows():
        month_name = str(row.get("Mensal", "") or "").strip().upper()

        # Ignora linhas que não sejam meses válidos
        if month_name not in MONTHS_MAP:
            logger.debug(f"Linha ignorada (não é mês): '{month_name}'")
            continue

        mes = f"{ANO_REFERENCIA}-{MONTHS_MAP[month_name]}"

        faturamento   = round(_clean_numeric(row.get("Faturamento")), 2)
        despesa_frete = round(_clean_numeric(row.get("Despesa c/Frete")), 2)

        # Recalcula percentual sempre para garantir consistência
        percentual_frete = round((despesa_frete / faturamento) * 100, 4) if faturamento > 0 else 0.0

        entry = {
            "mes":                     mes,
            "faturamento":             faturamento,
            "despesa_frete":           despesa_frete,
            "percentual_frete":        percentual_frete,
            "frete_sobre_faturamento": despesa_frete,  # valor absoluto = despesa frete
            "pedidos_entregues":       int(_clean_numeric(row.get("Pedidos Entregues"))),
            "recebimento_caixas":      int(_clean_numeric(row.get("Recebimento (Caixas)"))),
            "inclusao_servicos":       int(_clean_numeric(row.get("Inclusão de Serviços (Itens)"))),
            "notas_faturadas":         int(_clean_numeric(row.get("Quantidade de Notas Faturadas"))),
        }

        result.append(entry)

    meses_com_dados = [r for r in result if _has_real_data(r)]
    meses_futuros   = [r for r in result if not _has_real_data(r)]

    logger.info(
        f"Transformação concluída: {len(meses_com_dados)} meses com dados, "
        f"{len(meses_futuros)} meses futuros."
    )

    return {
        "mensal": result,
        "mensal_com_dados": meses_com_dados,
        "meta": {
            "total_meses":       len(result),
            "meses_preenchidos": len(meses_com_dados),
            "meses_futuros":     len(meses_futuros),
            "fonte":             os.path.basename(EXCEL_FILE),
            "aba":               SHEET_NAME,
            "ano_referencia":    ANO_REFERENCIA,
            "ultima_atualizacao": datetime.fromtimestamp(os.path.getmtime(EXCEL_FILE)).strftime('%d/%m/%Y %H:%M:%S')
        },
    }


# -----------------------------------------------------------------------
# API pública do serviço (com cache)
# -----------------------------------------------------------------------

def get_controle_operacional(force_refresh: bool = False) -> dict:
    """
    Retorna os dados do Controle Operacional com cache automático.

    Args:
        force_refresh: Se True, ignora o cache e relê o Excel.

    Returns:
        dict com chaves 'mensal', 'mensal_com_dados' e 'meta'.
    """
    cache_key = "controle_operacional"

    if not force_refresh:
        cached = _get_cache(cache_key)
        if cached is not None:
            logger.debug("Retornando dados do cache.")
            return cached

    data = _load_and_transform()
    _set_cache(cache_key, data)
    return data


def get_kpis_frete() -> dict:
    """
    Calcula e retorna os KPIs consolidados de frete para uso no dashboard.

    KPIs retornados:
      - total_faturamento: soma do faturamento dos meses com dados
      - total_despesa_frete: soma da despesa de frete
      - percentual_frete_medio: média ponderada do percentual por mês
      - total_pedidos_entregues
      - total_recebimento_caixas
      - total_inclusao_servicos
      - total_notas_faturadas
      - ultimo_mes: dados do mês mais recente com informações
    """
    data = get_controle_operacional()
    meses = data["mensal_com_dados"]

    if not meses:
        return {
            "total_faturamento": 0,
            "total_despesa_frete": 0,
            "percentual_frete_medio": 0,
            "total_pedidos_entregues": 0,
            "total_recebimento_caixas": 0,
            "total_inclusao_servicos": 0,
            "total_notas_faturadas": 0,
            "ultimo_mes": None,
        }

    total_faturamento   = sum(m["faturamento"] for m in meses)
    total_frete         = sum(m["despesa_frete"] for m in meses)
    pct_medio           = round((total_frete / total_faturamento) * 100, 4) if total_faturamento > 0 else 0.0

    return {
        "total_faturamento":       round(total_faturamento, 2),
        "total_despesa_frete":     round(total_frete, 2),
        "percentual_frete_medio":  pct_medio,
        "total_pedidos_entregues": sum(m["pedidos_entregues"] for m in meses),
        "total_recebimento_caixas": sum(m["recebimento_caixas"] for m in meses),
        "total_inclusao_servicos": sum(m["inclusao_servicos"] for m in meses),
        "total_notas_faturadas":   sum(m["notas_faturadas"] for m in meses),
        "ultimo_mes":              meses[-1],
        "ultima_atualizacao":      datetime.fromtimestamp(os.path.getmtime(EXCEL_FILE)).strftime('%d/%m/%Y %H:%M:%S')
    }
