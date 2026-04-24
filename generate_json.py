import pandas as pd
import json

file_path = r'c:\Dash_logistica_oficial\Gerenciamento de Frete.xlsx'
df = pd.read_excel(file_path, sheet_name="Controle Operacional")

months_map = {
    "JANEIRO": "01",
    "FEVEREIRO": "02",
    "MARÇO": "03",
    "ABRIL": "04",
    "MAIO": "05",
    "JUNHO": "06",
    "JULHO": "07",
    "AGOSTO": "08",
    "SETEMBRO": "09",
    "OUTUBRO": "10",
    "NOVEMBRO": "11",
    "DEZEMBRO": "12"
}

def clean_value(val):
    if pd.isna(val) or val == "-" or str(val).strip() == "":
        return 0
    if isinstance(val, str):
        val = val.replace("R$", "").replace("%", "").replace(".", "").replace(",", ".").strip()
        try:
            return float(val)
        except ValueError:
            return 0
    return float(val)

result = []
for index, row in df.iterrows():
    month_name = str(row.get("Mensal", "")).strip().upper()
    if month_name not in months_map:
        continue # Ignore empty rows or totals
    
    mes = f"2026-{months_map[month_name]}"
    
    faturamento = clean_value(row.get("Faturamento"))
    despesa_frete = clean_value(row.get("Despesa c/Frete"))
    
    # Calculate percentage
    if faturamento > 0:
        percentual_frete = round((despesa_frete / faturamento) * 100, 2)
    else:
        percentual_frete = 0.0
        
    pedidos_entregues = int(clean_value(row.get("Pedidos Entregues")))
    recebimento_caixas = int(clean_value(row.get("Recebimento (Caixas)")))
    inclusao_servicos = int(clean_value(row.get("Inclusão de Serviços (Itens)")))
    notas_faturadas = int(clean_value(row.get("Quantidade de Notas Faturadas")))
    
    result.append({
        "mes": mes,
        "faturamento": faturamento,
        "despesa_frete": despesa_frete,
        "percentual_frete": percentual_frete,
        "frete_sobre_faturamento": despesa_frete,
        "pedidos_entregues": pedidos_entregues,
        "recebimento_caixas": recebimento_caixas,
        "inclusao_servicos": inclusao_servicos,
        "notas_faturadas": notas_faturadas
    })

output = {"mensal": result}

with open("final_output.json", "w", encoding="utf-8") as f:
    json.dump(output, f, indent=2, ensure_ascii=False)
