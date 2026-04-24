import pandas as pd
import json

try:
    file_path = r'c:\Dash_logistica_oficial\Gerenciamento de Frete.xlsx'
    xl = pd.ExcelFile(file_path)
    res = {"status": "success", "sheets": xl.sheet_names}
except Exception as e:
    res = {"status": "error", "message": str(e)}

with open('output.json', 'w', encoding='utf-8') as f:
    json.dump(res, f, ensure_ascii=False)
