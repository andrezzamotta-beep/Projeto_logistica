# Backend — Dashboard Logístico Criffer
## Gerenciamento de Frete

### Como iniciar

```bash
cd backend
python -m uvicorn main:app --host 0.0.0.0 --port 8000 --reload
```

Acesse a documentação interativa em: http://localhost:8000/docs

---

### Variáveis de ambiente (`.env`)

| Variável | Padrão | Descrição |
|---|---|---|
| `EXCEL_FRETE_PATH` | `./data/Gerenciamento de Frete.xlsx` | Caminho do arquivo Excel |
| `ANO_REFERENCIA` | `2026` | Ano dos dados mensais |
| `CACHE_TTL_SECONDS` | `300` | TTL do cache em segundos |
| `CORS_ORIGINS` | `http://localhost:3000,...` | Origens permitidas pelo CORS |

---

### Endpoints disponíveis

| Método | Endpoint | Descrição |
|---|---|---|
| GET | `/` | Status da API |
| GET | `/health` | Health check |
| GET | `/api/logistica/kpis` | KPIs consolidados |
| GET | `/api/logistica/faturamento` | Série temporal de faturamento |
| GET | `/api/logistica/recebimentos` | Recebimentos e inclusões mensais |
| GET | `/api/logistica/frete/mensal` | Todos os 12 meses |
| GET | `/api/logistica/frete/mensal/dados` | Apenas meses com dados reais |
| POST | `/api/logistica/frete/refresh` | Invalida o cache |

### Query params extras em `/api/logistica/frete/mensal`

- `?apenas_dados=true` → retorna só meses preenchidos
- `?force_refresh=true` → ignora o cache e relê o Excel
