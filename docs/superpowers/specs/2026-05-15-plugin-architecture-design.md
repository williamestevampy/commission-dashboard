# Design: Plugin Architecture — Dashboard WBL PRIME para GitHub

**Data:** 2026-05-15  
**Status:** Aprovado  
**Autor:** William Estevam

---

## Objetivo

Transformar o Dashboard de Comissões WBL PRIME em um projeto público de GitHub genérico, portável e extensível, que qualquer pessoa possa clonar, configurar com sua própria base de dados e rodar sem modificar o código-fonte.

---

## Escopo

- Arquitetura de conectores com interface comum (`BaseConnector`)
- 7 conectores: Excel, SQLite, MySQL, PostgreSQL, CSV, Google Sheets, API REST
- Schema configurável via `config.json` e painel `⚙️` do dashboard (empresas, meses, colunas)
- Portabilidade: `.env.example`, caminhos relativos, `.gitignore`, `sample_data.csv`, `README.md`
- Testes para os novos conectores e para o schema genérico

---

## Arquitetura

### Interface BaseConnector

Arquivo: `connectors/base.py`

```python
from abc import ABC, abstractmethod
import pandas as pd

class BaseConnector(ABC):
    def __init__(self, config: dict, schema: dict):
        self.config = config
        self.schema = schema

    @abstractmethod
    def load(self) -> pd.DataFrame:
        """Retorna DataFrame com colunas padronizadas conforme schema."""
        ...

    @abstractmethod
    def test_connection(self) -> str:
        """Retorna '' se conexão OK, mensagem de erro se falhar."""
        ...
```

Todos os conectores recebem `config` (parâmetros de conexão) e `schema` (mapeamento de colunas e lista de empresas/períodos). Isso elimina qualquer hardcode dentro dos conectores.

### Conectores

| Arquivo | Fonte | Dependência |
|---|---|---|
| `connectors/excel.py` | .xlsx | openpyxl (já presente) |
| `connectors/sqlite.py` | SQLite | stdlib sqlite3 |
| `connectors/mysql.py` | MySQL/MariaDB | mysql-connector-python (opcional) |
| `connectors/postgresql.py` | PostgreSQL | psycopg2-binary (opcional) |
| `connectors/csv_connector.py` | .csv | pandas (já presente) |
| `connectors/google_sheets.py` | Google Sheets | gspread + google-auth (opcional) |
| `connectors/api_rest.py` | API REST JSON | requests (opcional) |

### Orquestrador (`data_loader.py`)

`data_loader.py` vira um módulo fino com duas responsabilidades:
1. Ler `config.json` e instanciar o conector correto
2. Aplicar o schema (filtros de empresa, mapeamento de colunas mensais) ao DataFrame retornado pelo conector

A função pública `load_data()` mantém a mesma assinatura atual — nenhuma mudança em `dashboard.py`, `charts.py` ou nos testes existentes.

---

## Schema Configurável

### Estrutura no `config.json`

```json
{
  "source": "sqlite",
  "schema": {
    "companies": ["JURATOYS", "MAPED"],
    "company_column": "empresa",
    "value_column": "valor",
    "commission_pct_column": "comissao_pct",
    "commission_val_column": "valor_comissao",
    "client_column": "cliente",
    "billed_column": "faturado",
    "balance_column": "saldo",
    "total_billed_column": "total_faturado",
    "period_columns": [
      "MAIO/25", "JUNHO/25", "JULHO/25", "AGOSTO/25",
      "SETEMBRO/25", "OUTUBRO/25", "NOVEMBRO/25", "DEZEMBRO/25",
      "JAN/26", "FEV/26", "MARÇO/26", "ABRIL/26", "MAIO/26", "JUNHO/26"
    ]
  },
  "excel": { "path": "./sample_data.xlsx", "sheet": "Planilha1" },
  "sqlite": { "path": "./banco_comissoes.db" },
  "mysql": { "host": "localhost", "port": 3306, "database": "", "user": "", "password": "", "query": "SELECT * FROM comissoes" },
  "postgresql": { "host": "localhost", "port": 5432, "database": "", "user": "", "password": "", "query": "SELECT * FROM comissoes" },
  "csv": { "path": "./sample_data.csv", "separator": "," },
  "google_sheets": { "spreadsheet_id": "", "sheet_name": "Planilha1", "credentials_file": "credentials.json" },
  "api_rest": { "url": "", "method": "GET", "headers": {}, "data_path": "data" }
}
```

### Painel ⚙️ no dashboard

Novas seções adicionadas à sidebar existente:
- **Empresas**: multi-select das empresas detectadas na base (não mais fixo em JURATOYS/MAPED)
- **Período**: seleção das colunas mensais a incluir na análise
- **Salvar schema**: grava alterações no `config.json`

---

## Portabilidade

### Arquivos novos no repositório

| Arquivo | Finalidade |
|---|---|
| `.env.example` | Template de variáveis sensíveis sem valores reais |
| `sample_data.csv` | Dados fictícios para demonstração após clone |
| `README.md` | Instalação, configuração e uso passo a passo |
| `.gitignore` | Exclui banco_comissoes.db, .env, credentials.json, __pycache__ |

### `.env.example`

```
# MySQL / PostgreSQL
DB_HOST=localhost
DB_PORT=5432
DB_NAME=
DB_USER=
DB_PASSWORD=

# Google Sheets
GOOGLE_SHEETS_CREDENTIALS_FILE=credentials.json
GOOGLE_SHEETS_SPREADSHEET_ID=
```

### `requirements.txt` — grupos

```
# Core (obrigatório)
streamlit>=1.32
pandas>=2.0
openpyxl>=3.1
plotly>=5.0
matplotlib>=3.8

# Conectores opcionais (instale só o que usar)
# PostgreSQL:    psycopg2-binary
# MySQL:         mysql-connector-python
# Google Sheets: gspread google-auth
# API REST:      requests
```

### `config.json` — caminhos relativos por padrão

```json
"sqlite": { "path": "./banco_comissoes.db" },
"excel":  { "path": "./sample_data.xlsx", "sheet": "Planilha1" },
"csv":    { "path": "./sample_data.csv" }
```

Nenhum caminho absoluto de máquina no repositório.

---

## Testes

### Testes existentes (21) — mantidos sem alteração

A interface `load_data()` não muda, portanto todos os 21 testes atuais continuam passando.

### Novos testes em `tests/test_connectors.py`

| Teste | O que valida |
|---|---|
| `test_csv_connector_loads_sample_data` | CSV carrega colunas corretas do sample_data.csv |
| `test_base_connector_interface` | Qualquer conector implementa load() e test_connection() |
| `test_schema_from_config` | Empresas/meses lidos do config, não hardcoded |
| `test_postgresql_missing_dep_error` | Mensagem clara quando psycopg2 não instalado |
| `test_google_sheets_missing_dep_error` | Mensagem clara quando gspread não instalado |
| `test_api_rest_connector_mock` | APIRESTConnector processa JSON mockado corretamente |

---

## Estrutura Final do Repositório

```
Dashboard Comissão/
├── connectors/
│   ├── __init__.py
│   ├── base.py
│   ├── excel.py
│   ├── sqlite.py
│   ├── mysql.py
│   ├── postgresql.py
│   ├── csv_connector.py
│   ├── google_sheets.py
│   └── api_rest.py
├── tests/
│   ├── conftest.py
│   ├── test_connectors.py       ← novo
│   ├── test_charts.py
│   ├── test_data_loader.py
│   ├── test_logo_utils.py
│   └── test_pdf_export.py
├── docs/
│   └── superpowers/specs/
│       └── 2026-05-15-plugin-architecture-design.md
├── dashboard.py
├── data_loader.py               ← refatorado (orquestrador fino)
├── charts.py
├── pdf_export.py
├── logo_utils.py
├── excel_para_banco.py
├── config.json                  ← expandido com schema + novos conectores
├── .env.example                 ← novo
├── .gitignore                   ← novo
├── sample_data.csv              ← novo
├── README.md                    ← novo
├── requirements.txt             ← atualizado com grupos opcionais
├── banco_comissoes.db
├── logo_wbl.png
├── instalar.bat
├── iniciar.bat
└── converter.bat
```

---

## O que NÃO muda

- Interface pública `load_data()` — compatibilidade total com código existente
- `dashboard.py` — nenhuma mudança estrutural, só novas seções no painel ⚙️
- `charts.py`, `pdf_export.py`, `logo_utils.py` — sem alterações
- 21 testes existentes — todos continuam passando

---

## Critérios de aceitação

1. `py -m pytest tests/ -v` → todos os testes passando (21 existentes + novos)
2. Clonar o repositório em uma máquina limpa, rodar `instalar.bat` e `iniciar.bat` → dashboard abre com `sample_data.csv` sem configuração adicional
3. Trocar `"source"` no `config.json` para qualquer um dos 7 conectores → dashboard carrega sem erro (dado que as dependências opcionais estejam instaladas)
4. Mudar `"companies"` no schema para nomes fictícios → dashboard exibe as novas empresas corretamente
5. Nenhum caminho absoluto presente no repositório commitado