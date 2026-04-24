import pandas as pd
import json

try:
    file_path = r'c:\Dash_logistica_oficial\Gerenciamento de Frete.xlsx'
    df = pd.read_excel(file_path, sheet_name="Controle Operacional", nrows=10)
    
    # Get columns
    cols = df.columns.tolist()
    
    # Get sample data
    data = df.head(5).to_dict(orient="records")
    
    res = {
        "status": "success",
        "columns": cols,
        "sample": data
    }
except Exception as e:
    res = {"status": "error", "message": str(e)}

with open('output_peek.json', 'w', encoding='utf-8') as f:
    # replace NaN with None for json serialization
    import math
    def clean(x):
        if isinstance(x, float) and math.isnan(x):
            return None
        return x
    
    for row in res.get("sample", []):
        for k in row:
            row[k] = clean(row[k])
            
    json.dump(res, f, ensure_ascii=False, indent=2, default=str)
