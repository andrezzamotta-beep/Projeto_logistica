"""
Script de extração e transformação dos dados da aba 'Controle Operacional'
do arquivo Gerenciamento de Frete.xlsx

Estrutura identificada:
  - Linha 0:    Cabeçalho principal
  - Linhas 1-12: Dados mensais (Jan a Dez) do ano 2026
  - Linha 13:   TOTAL — ignorado
  - Linhas 14+: Outros blocos (categorias, histórico) — ignorados
"""

import pandas as pd
import json
import math

# -----------------------------------------------------------------------
# Configuração
# -----------------------------------------------------------------------
FILE_PATH = r'c:\Dash_logistica_oficial\Gerenciamento de Frete.xlsx'
SHEET_NAME = "Controle Operacional"
ANO = 2026
OUTPUT_FILE = r'c:\Dash_logistica_oficial\controle_operacional.json'

# Mapeamento mês PT → número
MONTHS_MAP = {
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

def clean_numeric(val) -> float:
    """Converte qualquer valor para float limpo. Retorna 0.0 em caso de falha."""
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        if math.isnan(val):
            return 0.0
        return float(val)
    # String
    s = str(val).strip()
    if s in ("-", "", "nan", "None"):
        return 0.0
    s = s.replace("R$", "").replace("%", "").replace(".", "").replace(",", ".").strip()
    try:
        return float(s)
    except ValueError:
        return 0.0


def has_real_data(row: dict) -> bool:
    """Retorna True se o mês tiver pelo menos um campo com valor > 0."""
    return any([
        row["faturamento"] > 0,
        row["despesa_frete"] > 0,
        row["pedidos_entregues"] > 0,
        row["recebimento_caixas"] > 0,
        row["inclusao_servicos"] > 0,
        row["notas_faturadas"] > 0,
    ])


# -----------------------------------------------------------------------
# Leitura: apenas o primeiro bloco (linha 0 = header, linhas 1-12 = dados)
# -----------------------------------------------------------------------
df_raw = pd.read_excel(
    FILE_PATH,
    sheet_name=SHEET_NAME,
    header=None,      # Lemos sem header automático
    nrows=13,         # Cabeçalho + 12 meses (linha 13 = TOTAL, stop antes)
)

# Primeira linha é o cabeçalho
header = df_raw.iloc[0].tolist()
df = df_raw.iloc[1:].copy()
df.columns = header
df.reset_index(drop=True, inplace=True)

print("Colunas detectadas:", header)
print(f"Linhas de dados: {len(df)}")

# -----------------------------------------------------------------------
# Transformação
# -----------------------------------------------------------------------
result = []

for _, row in df.iterrows():
    month_name = str(row.get("Mensal", "")).strip().upper()

    # Ignora linhas que não sejam meses válidos (TOTAL, nan, etc.)
    if month_name not in MONTHS_MAP:
        continue

    mes = f"{ANO}-{MONTHS_MAP[month_name]}"

    faturamento   = round(clean_numeric(row.get("Faturamento")), 2)
    despesa_frete = round(clean_numeric(row.get("Despesa c/Frete")), 2)

    # Percentual: recalcula sempre para garantir consistência
    if faturamento > 0:
        percentual_frete = round((despesa_frete / faturamento) * 100, 4)
    else:
        percentual_frete = 0.0

    pedidos_entregues = int(clean_numeric(row.get("Pedidos Entregues")))
    recebimento_caixas = int(clean_numeric(row.get("Recebimento (Caixas)")))
    inclusao_servicos  = int(clean_numeric(row.get("Inclusão de Serviços (Itens)")))
    notas_faturadas    = int(clean_numeric(row.get("Quantidade de Notas Faturadas")))

    entry = {
        "mes":                    mes,
        "faturamento":            faturamento,
        "despesa_frete":          despesa_frete,
        "percentual_frete":       percentual_frete,
        "frete_sobre_faturamento": despesa_frete,  # Valor absoluto = despesa frete
        "pedidos_entregues":      pedidos_entregues,
        "recebimento_caixas":     recebimento_caixas,
        "inclusao_servicos":      inclusao_servicos,
        "notas_faturadas":        notas_faturadas,
    }

    result.append(entry)

# -----------------------------------------------------------------------
# Separa meses com dados reais dos futuros (ainda vazios)
# -----------------------------------------------------------------------
meses_com_dados = [r for r in result if has_real_data(r)]
meses_futuros   = [r for r in result if not has_real_data(r)]

print(f"\nMeses com dados reais: {len(meses_com_dados)}")
print(f"Meses futuros (zeros): {len(meses_futuros)}")

# -----------------------------------------------------------------------
# Saída final
# -----------------------------------------------------------------------
output = {
    "mensal": result,          # Todos os meses (mesmos campos)
    "mensal_com_dados": meses_com_dados,  # Apenas meses preenchidos
    "meta": {
        "total_meses": len(result),
        "meses_preenchidos": len(meses_com_dados),
        "meses_futuros": len(meses_futuros),
        "fonte": "Gerenciamento de Frete.xlsx",
        "aba": SHEET_NAME,
        "ano_referencia": ANO,
    }
}

with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
    json.dump(output, f, indent=2, ensure_ascii=False)

print(f"\n✅ JSON gerado com sucesso: {OUTPUT_FILE}")

# Preview dos dados reais
print("\n--- Preview dos meses com dados ---")
for m in meses_com_dados:
    print(f"  {m['mes']}: Faturamento=R${m['faturamento']:,.2f} | Frete=R${m['despesa_frete']:,.2f} | %={m['percentual_frete']}%")
