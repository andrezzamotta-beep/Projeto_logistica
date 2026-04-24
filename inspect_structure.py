import pandas as pd
import json
import math

file_path = r'c:\Dash_logistica_oficial\Gerenciamento de Frete.xlsx'

# Ler sem nenhum filtro para ver a estrutura real
df = pd.read_excel(file_path, sheet_name="Controle Operacional", header=None)

# Salvar tudo como string para inspecionar
rows = []
for i, row in df.iterrows():
    rows.append({
        "linha": i,
        "dados": [str(v) for v in row.tolist()]
    })

with open('raw_structure.json', 'w', encoding='utf-8') as f:
    json.dump(rows, f, ensure_ascii=False, indent=2)

print(f"Total de linhas: {len(rows)}")
print(f"Total de colunas: {len(df.columns)}")
