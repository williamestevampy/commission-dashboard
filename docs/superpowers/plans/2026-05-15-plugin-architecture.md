# Plugin Architecture Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Refatorar o Dashboard WBL PRIME em uma arquitetura de conectores genérica, portável e publicável no GitHub, suportando 7 fontes de dados com schema configurável.

**Architecture:** BaseConnector ABC define `load()`, `test_connection()`, `load_kpis()`, `load_monthly_totals()`. `data_loader.py` vira um orquestrador fino que instancia o conector correto via `config.json` e chama `_build_result()` com schema genérico. Backward compat: aliases `df_juratoys`/`df_maped` permanecem no dict de retorno.

**Tech Stack:** Python 3.14, Streamlit, Pandas, Plotly, openpyxl, sqlite3, psycopg2-binary, mysql-connector-python, gspread, google-auth, requests

---

## Mapa de arquivos

| Ação | Arquivo | Responsabilidade |
|---|---|---|
| Criar | `connectors/__init__.py` | Exporta CONNECTOR_MAP |
| Criar | `connectors/base.py` | BaseConnector ABC + `_period_to_sql()` |
| Criar | `connectors/excel.py` | ExcelConnector |
| Criar | `connectors/sqlite.py` | SQLiteConnector |
| Criar | `connectors/mysql.py` | MySQLConnector |
| Criar | `connectors/postgresql.py` | PostgreSQLConnector |
| Criar | `connectors/csv_connector.py` | CSVConnector |
| Criar | `connectors/google_sheets.py` | GoogleSheetsConnector |
| Criar | `connectors/api_rest.py` | APIRESTConnector |
| Criar | `tests/test_connectors.py` | Testes dos conectores |
| Criar | `sample_data.csv` | Dados fictícios para demo |
| Criar | `.env.example` | Template de variáveis sensíveis |
| Criar | `.gitignore` | Exclui arquivos locais/sensíveis |
| Criar | `README.md` | Instruções de instalação e uso |
| Modificar | `data_loader.py` | Orquestrador fino, schema genérico |
| Modificar | `charts.py` | Remove import MONTHS, adiciona periods param |
| Modificar | `dashboard.py` | UI dos 7 conectores + schema settings |
| Modificar | `config.json` | Schema + 7 conectores |
| Modificar | `requirements.txt` | Core + grupos opcionais |
| Modificar | `tests/conftest.py` | Remove import MONTHS de data_loader |

---

## Task 1: Expandir config.json

**Files:**
- Modify: `config.json`

- [ ] **Step 1: Substituir config.json pelo novo conteúdo**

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
      "MAIO/25","JUNHO/25","JULHO/25","AGOSTO/25","SETEMBRO/25",
      "OUTUBRO/25","NOVEMBRO/25","DEZEMBRO/25","JAN/26","FEV/26",
      "MARÇO/26","ABRIL/26","MAIO/26","JUNHO/26"
    ]
  },
  "excel": {
    "path": "./sample_data.xlsx",
    "sheet": "Planilha1"
  },
  "sqlite": {
    "path": "./banco_comissoes.db"
  },
  "mysql": {
    "host": "localhost",
    "port": 3306,
    "database": "",
    "user": "",
    "password": "",
    "query": "SELECT * FROM comissoes"
  },
  "postgresql": {
    "host": "localhost",
    "port": 5432,
    "database": "",
    "user": "",
    "password": "",
    "query": "SELECT * FROM comissoes"
  },
  "csv": {
    "path": "./sample_data.csv",
    "separator": ","
  },
  "google_sheets": {
    "spreadsheet_id": "",
    "sheet_name": "Planilha1",
    "credentials_file": "credentials.json"
  },
  "api_rest": {
    "url": "",
    "method": "GET",
    "headers": {},
    "data_path": "data"
  }
}
```

- [ ] **Step 2: Verificar JSON válido**

```bash
py -c "import json; json.load(open('config.json')); print('OK')"
```
Esperado: `OK`

- [ ] **Step 3: Commit**

```bash
git add config.json
git commit -m "config: expand with schema and 7 connector templates"
```

---

## Task 2: BaseConnector + pacote connectors/

**Files:**
- Create: `connectors/__init__.py`
- Create: `connectors/base.py`
- Create: `tests/test_connectors.py`

- [ ] **Step 1: Escrever o teste que falha**

```python
# tests/test_connectors.py
import pytest
import pandas as pd
from connectors.base import BaseConnector, _period_to_sql


class _MockConnector(BaseConnector):
    def load(self) -> pd.DataFrame:
        return pd.DataFrame({'empresa': ['ACME'], 'valor': [100.0]})

    def test_connection(self) -> str:
        return ''


def test_base_connector_interface():
    conn = _MockConnector(config={}, schema={'companies': ['ACME'], 'period_columns': []})
    df = conn.load()
    assert isinstance(df, pd.DataFrame)
    assert conn.test_connection() == ''


def test_base_connector_load_kpis_returns_none_by_default():
    conn = _MockConnector(config={}, schema={})
    assert conn.load_kpis(pd.DataFrame()) is None


def test_base_connector_load_monthly_totals_returns_none_by_default():
    conn = _MockConnector(config={}, schema={})
    assert conn.load_monthly_totals(pd.DataFrame()) is None


def test_period_to_sql_basic():
    assert _period_to_sql('MAIO/25') == 'maio_25'


def test_period_to_sql_accented():
    assert _period_to_sql('MARÇO/26') == 'marco_26'


def test_period_to_sql_jan():
    assert _period_to_sql('JAN/26') == 'jan_26'
```

- [ ] **Step 2: Rodar para confirmar falha**

```bash
py -m pytest tests/test_connectors.py -v
```
Esperado: `ERROR` — `connectors.base` não encontrado.

- [ ] **Step 3: Criar `connectors/__init__.py` vazio**

```python
# connectors/__init__.py
```

- [ ] **Step 4: Criar `connectors/base.py`**

```python
# connectors/base.py
from abc import ABC, abstractmethod
import unicodedata
import pandas as pd


def _period_to_sql(period: str) -> str:
    """'MAIO/25' → 'maio_25', 'MARÇO/26' → 'marco_26'"""
    normalized = unicodedata.normalize('NFKD', period).encode('ascii', 'ignore').decode()
    return normalized.lower().replace('/', '_').replace(' ', '_')


class BaseConnector(ABC):
    def __init__(self, config: dict, schema: dict):
        self.config = config
        self.schema = schema

    @abstractmethod
    def load(self) -> pd.DataFrame:
        """Return DataFrame with columns matching schema column names."""
        ...

    @abstractmethod
    def test_connection(self) -> str:
        """Return '' if OK, error message if failed."""
        ...

    def load_kpis(self, df: pd.DataFrame) -> dict | None:
        """Return pre-computed KPIs if available, None to compute from df."""
        return None

    def load_monthly_totals(self, df: pd.DataFrame) -> dict | None:
        """Return pre-computed monthly totals if available, None to compute from df."""
        return None
```

- [ ] **Step 5: Rodar testes para confirmar passa**

```bash
py -m pytest tests/test_connectors.py -v
```
Esperado: `7 passed`

- [ ] **Step 6: Commit**

```bash
git add connectors/ tests/test_connectors.py
git commit -m "feat: add BaseConnector ABC and connectors package"
```

---

## Task 3: ExcelConnector

**Files:**
- Create: `connectors/excel.py`
- Modify: `tests/test_connectors.py` (adicionar testes)

- [ ] **Step 1: Adicionar testes ao test_connectors.py**

```python
# Adicionar ao final de tests/test_connectors.py
from connectors.excel import ExcelConnector

_SCHEMA = {
    'companies': ['JURATOYS', 'MAPED'],
    'company_column': 'empresa',
    'value_column': 'valor',
    'commission_pct_column': 'comissao_pct',
    'commission_val_column': 'valor_comissao',
    'period_columns': [
        'MAIO/25', 'JUNHO/25', 'JULHO/25', 'AGOSTO/25', 'SETEMBRO/25',
        'OUTUBRO/25', 'NOVEMBRO/25', 'DEZEMBRO/25', 'JAN/26', 'FEV/26',
        'MARÇO/26', 'ABRIL/26', 'MAIO/26', 'JUNHO/26',
    ],
}


def test_excel_connector_load_returns_dataframe(sample_excel):
    conn = ExcelConnector(config={'path': sample_excel, 'sheet': 'Planilha1'}, schema=_SCHEMA)
    df = conn.load()
    assert isinstance(df, pd.DataFrame)
    assert len(df) == 3
    assert 'empresa' in df.columns
    assert 'valor' in df.columns


def test_excel_connector_load_kpis(sample_excel):
    conn = ExcelConnector(config={'path': sample_excel, 'sheet': 'Planilha1'}, schema=_SCHEMA)
    df = conn.load()
    kpis = conn.load_kpis(df)
    assert kpis is not None
    assert kpis['total_vendido'] == pytest.approx(17000.0)
    assert kpis['total_comissao'] == pytest.approx(1230.0)


def test_excel_connector_test_connection_missing_file():
    conn = ExcelConnector(config={'path': '/nao/existe.xlsx', 'sheet': 'Planilha1'}, schema=_SCHEMA)
    err = conn.test_connection()
    assert err != ''
    assert 'não encontrado' in err.lower() or 'not found' in err.lower()
```

- [ ] **Step 2: Rodar para confirmar falha**

```bash
py -m pytest tests/test_connectors.py::test_excel_connector_load_returns_dataframe -v
```
Esperado: `ImportError` — ExcelConnector não existe.

- [ ] **Step 3: Criar `connectors/excel.py`**

```python
# connectors/excel.py
import openpyxl
import pandas as pd
from connectors.base import BaseConnector


class _Col:
    CLIENTE = 0
    DATA = 1
    VALOR = 2
    FATURADO = 3
    SALDO = 4
    TOTAL_FAT = 6
    COM_PCT = 7
    COM_VAL = 8
    EMPRESA = 9
    FAT_STATUS = 10
    FATURAMENTO = 11
    PARCELAS = 12
    MONTH_START = 13


class ExcelConnector(BaseConnector):
    def __init__(self, config: dict, schema: dict):
        super().__init__(config, schema)
        self._rows_cache: list | None = None

    def _read_rows(self) -> list:
        if self._rows_cache is None:
            path = self.config.get('path', '')
            sheet = self.config.get('sheet', 'Planilha1')
            try:
                wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            except FileNotFoundError:
                raise FileNotFoundError(f'Arquivo Excel não encontrado: {path}')
            if sheet not in wb.sheetnames:
                wb.close()
                raise ValueError(f"Aba '{sheet}' não encontrada.")
            ws = wb[sheet]
            self._rows_cache = [
                r for r in ws.iter_rows(values_only=True) if any(v is not None for v in r)
            ]
            wb.close()
        return self._rows_cache

    def test_connection(self) -> str:
        try:
            self._rows_cache = None
            self._read_rows()
            return ''
        except Exception as e:
            return str(e)

    def load(self) -> pd.DataFrame:
        all_rows = self._read_rows()
        periods = self.schema.get('period_columns', [])
        companies = tuple(self.schema.get('companies', ('JURATOYS', 'MAPED')))
        data_rows = all_rows[1:]

        records = []
        for r in data_rows:
            if r[_Col.EMPRESA] not in companies:
                continue
            if not isinstance(r[_Col.VALOR], (int, float)):
                continue
            rec = {
                'cliente': (r[_Col.CLIENTE] or '').strip(),
                'data_pedido': r[_Col.DATA],
                'valor': float(r[_Col.VALOR] or 0),
                'faturado': float(r[_Col.FATURADO] or 0),
                'saldo': float(r[_Col.SALDO] or 0),
                'total_faturado': float(r[_Col.TOTAL_FAT] or 0),
                'comissao_pct': round(float(r[_Col.COM_PCT] or 0) * 100),
                'valor_comissao': float(r[_Col.COM_VAL] or 0),
                'empresa': r[_Col.EMPRESA],
                'faturado_status': r[_Col.FAT_STATUS],
                'faturamento': r[_Col.FATURAMENTO],
                'parcelas': r[_Col.PARCELAS],
            }
            for i, period in enumerate(periods):
                idx = _Col.MONTH_START + i
                rec[period] = float(r[idx] or 0) if idx < len(r) else 0.0
            records.append(rec)

        return pd.DataFrame(records) if records else pd.DataFrame()

    def load_kpis(self, df: pd.DataFrame) -> dict | None:
        all_rows = self._read_rows()
        total_row = next((r for r in all_rows[1:] if r[_Col.CLIENTE] == 'TOTAL'), None)
        if total_row is None:
            return None
        return {
            'total_vendido': float(total_row[_Col.VALOR] or 0),
            'total_faturado': float(total_row[_Col.TOTAL_FAT] or 0),
            'saldo_receber': float(total_row[_Col.SALDO] or 0),
            'total_comissao': float(total_row[_Col.COM_VAL] or 0),
        }

    def load_monthly_totals(self, df: pd.DataFrame) -> dict | None:
        all_rows = self._read_rows()
        periods = self.schema.get('period_columns', [])
        total_row = next((r for r in all_rows[1:] if r[_Col.CLIENTE] == 'TOTAL'), None)
        if total_row is None:
            return None
        return {
            periods[i]: float(total_row[_Col.MONTH_START + i] or 0)
            for i in range(len(periods))
            if _Col.MONTH_START + i < len(total_row)
        }
```

- [ ] **Step 4: Rodar testes**

```bash
py -m pytest tests/test_connectors.py -v
```
Esperado: `10 passed`

- [ ] **Step 5: Commit**

```bash
git add connectors/excel.py tests/test_connectors.py
git commit -m "feat: add ExcelConnector"
```

---

## Task 4: SQLiteConnector

**Files:**
- Create: `connectors/sqlite.py`
- Modify: `tests/test_connectors.py`

- [ ] **Step 1: Adicionar testes**

```python
# Adicionar ao final de tests/test_connectors.py
import os
import sqlite3 as _sqlite3
from connectors.sqlite import SQLiteConnector


@pytest.fixture
def sample_sqlite(tmp_path):
    db_path = str(tmp_path / 'test.db')
    conn = _sqlite3.connect(db_path)
    conn.execute('''CREATE TABLE comissoes (
        cliente TEXT, data_pedido TEXT, valor REAL, faturado REAL, saldo REAL,
        total_faturado REAL, comissao_pct REAL, valor_comissao REAL,
        empresa TEXT, faturado_status TEXT, faturamento TEXT, parcelas INTEGER,
        maio_25 REAL, junho_25 REAL, julho_25 REAL, agosto_25 REAL, setembro_25 REAL,
        outubro_25 REAL, novembro_25 REAL, dezembro_25 REAL, jan_26 REAL, fev_26 REAL,
        marco_26 REAL, abril_26 REAL, maio_26 REAL, junho_26 REAL
    )''')
    conn.execute('''CREATE TABLE meta_kpis (
        total_vendido REAL, total_faturado REAL, saldo_receber REAL, total_comissao REAL,
        maio_25 REAL, junho_25 REAL, julho_25 REAL, agosto_25 REAL, setembro_25 REAL,
        outubro_25 REAL, novembro_25 REAL, dezembro_25 REAL, jan_26 REAL, fev_26 REAL,
        marco_26 REAL, abril_26 REAL, maio_26 REAL, junho_26 REAL
    )''')
    conn.execute(
        "INSERT INTO comissoes (cliente, valor, empresa, comissao_pct, valor_comissao, maio_25) "
        "VALUES ('CLI A', 10000.0, 'JURATOYS', 8.0, 800.0, 0.0)"
    )
    conn.execute(
        "INSERT INTO meta_kpis (total_vendido, total_faturado, saldo_receber, total_comissao) "
        "VALUES (10000.0, 8000.0, 200.0, 800.0)"
    )
    conn.commit()
    conn.close()
    return db_path


def test_sqlite_connector_load(sample_sqlite):
    conn = SQLiteConnector(config={'path': sample_sqlite}, schema=_SCHEMA)
    df = conn.load()
    assert len(df) == 1
    assert df.iloc[0]['empresa'] == 'JURATOYS'


def test_sqlite_connector_load_kpis(sample_sqlite):
    conn = SQLiteConnector(config={'path': sample_sqlite}, schema=_SCHEMA)
    df = conn.load()
    kpis = conn.load_kpis(df)
    assert kpis is not None
    assert kpis['total_vendido'] == pytest.approx(10000.0)


def test_sqlite_connector_missing_db():
    conn = SQLiteConnector(config={'path': '/nao/existe.db'}, schema=_SCHEMA)
    err = conn.test_connection()
    assert err != ''
```

- [ ] **Step 2: Rodar para confirmar falha**

```bash
py -m pytest tests/test_connectors.py::test_sqlite_connector_load -v
```
Esperado: `ImportError`

- [ ] **Step 3: Criar `connectors/sqlite.py`**

```python
# connectors/sqlite.py
import os
import sqlite3
import pandas as pd
from connectors.base import BaseConnector, _period_to_sql


class SQLiteConnector(BaseConnector):

    def test_connection(self) -> str:
        path = self.config.get('path', '')
        if not os.path.exists(path):
            return f'Banco SQLite não encontrado: {path}'
        try:
            conn = sqlite3.connect(path)
            conn.close()
            return ''
        except Exception as e:
            return str(e)

    def load(self) -> pd.DataFrame:
        path = self.config.get('path', '')
        if not os.path.exists(path):
            raise FileNotFoundError(f'Banco SQLite não encontrado: {path}\nExecute: py excel_para_banco.py')

        periods = self.schema.get('period_columns', [])
        companies = self.schema.get('companies', ['JURATOYS', 'MAPED'])
        conn = sqlite3.connect(path)
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        cur.execute('SELECT * FROM comissoes')
        rows = [dict(r) for r in cur.fetchall()]
        conn.close()

        records = []
        for row in rows:
            empresa = str(row.get('empresa', '') or '')
            if empresa not in companies:
                continue
            valor = float(row.get('valor', 0) or 0)
            if valor == 0:
                continue
            raw_pct = float(row.get('comissao_pct', 0) or 0)
            comissao_pct = round(raw_pct * 100) if raw_pct <= 1.0 else int(raw_pct)
            rec = {
                'cliente': str(row.get('cliente', '') or '').strip(),
                'data_pedido': row.get('data_pedido'),
                'valor': valor,
                'faturado': float(row.get('faturado', 0) or 0),
                'saldo': float(row.get('saldo', 0) or 0),
                'total_faturado': float(row.get('total_faturado', 0) or 0),
                'comissao_pct': comissao_pct,
                'valor_comissao': float(row.get('valor_comissao', 0) or 0),
                'empresa': empresa,
                'faturado_status': row.get('faturado_status'),
                'faturamento': row.get('faturamento'),
                'parcelas': row.get('parcelas'),
            }
            for period in periods:
                sql_col = _period_to_sql(period)
                rec[period] = float(row.get(sql_col, 0) or 0)
            records.append(rec)

        return pd.DataFrame(records) if records else pd.DataFrame()

    def load_kpis(self, df: pd.DataFrame) -> dict | None:
        path = self.config.get('path', '')
        if not os.path.exists(path):
            return None
        conn = sqlite3.connect(path)
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='meta_kpis'")
        if cur.fetchone() is None:
            conn.close()
            return None
        cur.execute('SELECT * FROM meta_kpis LIMIT 1')
        row = cur.fetchone()
        conn.close()
        if row is None:
            return None
        return {
            'total_vendido': float(row['total_vendido'] or 0),
            'total_faturado': float(row['total_faturado'] or 0),
            'saldo_receber': float(row['saldo_receber'] or 0),
            'total_comissao': float(row['total_comissao'] or 0),
        }

    def load_monthly_totals(self, df: pd.DataFrame) -> dict | None:
        path = self.config.get('path', '')
        periods = self.schema.get('period_columns', [])
        if not os.path.exists(path) or not periods:
            return None
        conn = sqlite3.connect(path)
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='meta_kpis'")
        if cur.fetchone() is None:
            conn.close()
            return None
        cur.execute('SELECT * FROM meta_kpis LIMIT 1')
        row = cur.fetchone()
        conn.close()
        if row is None:
            return None
        result = {}
        for period in periods:
            sql_col = _period_to_sql(period)
            try:
                result[period] = float(row[sql_col] or 0)
            except (IndexError, KeyError):
                result[period] = 0.0
        return result
```

- [ ] **Step 4: Rodar testes**

```bash
py -m pytest tests/test_connectors.py -v
```
Esperado: `13 passed`

- [ ] **Step 5: Commit**

```bash
git add connectors/sqlite.py tests/test_connectors.py
git commit -m "feat: add SQLiteConnector"
```

---

## Task 5: MySQLConnector

**Files:**
- Create: `connectors/mysql.py`
- Modify: `tests/test_connectors.py`

- [ ] **Step 1: Adicionar teste de dependência ausente**

```python
# Adicionar ao final de tests/test_connectors.py
from connectors.mysql import MySQLConnector


def test_mysql_connector_missing_dep_message(monkeypatch):
    import builtins
    real_import = builtins.__import__

    def mock_import(name, *args, **kwargs):
        if name == 'mysql.connector':
            raise ImportError('No module named mysql')
        return real_import(name, *args, **kwargs)

    monkeypatch.setattr(builtins, '__import__', mock_import)
    conn = MySQLConnector(
        config={'host': 'localhost', 'port': 3306, 'database': 'db',
                'user': 'u', 'password': 'p', 'query': 'SELECT * FROM comissoes'},
        schema=_SCHEMA,
    )
    err = conn.test_connection()
    assert 'mysql-connector-python' in err
```

- [ ] **Step 2: Rodar para confirmar falha**

```bash
py -m pytest tests/test_connectors.py::test_mysql_connector_missing_dep_message -v
```
Esperado: `ImportError` — MySQLConnector não existe.

- [ ] **Step 3: Criar `connectors/mysql.py`**

```python
# connectors/mysql.py
import pandas as pd
from connectors.base import BaseConnector, _period_to_sql

_DEP_MSG = 'mysql-connector-python não instalado. Execute: py -m pip install mysql-connector-python'


class MySQLConnector(BaseConnector):

    def _get_conn(self):
        try:
            import mysql.connector
        except ImportError:
            raise ImportError(_DEP_MSG)
        return mysql.connector.connect(
            host=self.config['host'],
            port=int(self.config.get('port', 3306)),
            database=self.config['database'],
            user=self.config['user'],
            password=self.config['password'],
            connection_timeout=5,
        )

    def test_connection(self) -> str:
        try:
            conn = self._get_conn()
            conn.close()
            return ''
        except ImportError:
            return _DEP_MSG
        except Exception as e:
            return str(e)

    def load(self) -> pd.DataFrame:
        conn = self._get_conn()
        cursor = conn.cursor(dictionary=True)
        cursor.execute(self.config.get('query', 'SELECT * FROM comissoes'))
        rows = cursor.fetchall()
        cursor.close()
        conn.close()

        periods = self.schema.get('period_columns', [])
        companies = self.schema.get('companies', ['JURATOYS', 'MAPED'])
        records = []
        for row in rows:
            empresa = str(row.get('empresa', '') or '')
            if empresa not in companies:
                continue
            valor = float(row.get('valor', 0) or 0)
            if valor == 0:
                continue
            raw_pct = float(row.get('comissao_pct', 0) or 0)
            comissao_pct = round(raw_pct * 100) if raw_pct <= 1.0 else int(raw_pct)
            rec = {
                'cliente': str(row.get('cliente', '') or '').strip(),
                'data_pedido': row.get('data_pedido'),
                'valor': valor,
                'faturado': float(row.get('faturado', 0) or 0),
                'saldo': float(row.get('saldo', 0) or 0),
                'total_faturado': float(row.get('total_faturado', 0) or 0),
                'comissao_pct': comissao_pct,
                'valor_comissao': float(row.get('valor_comissao', 0) or 0),
                'empresa': empresa,
                'faturado_status': row.get('faturado_status'),
                'faturamento': row.get('faturamento'),
                'parcelas': row.get('parcelas'),
            }
            for period in periods:
                sql_col = _period_to_sql(period)
                rec[period] = float(row.get(sql_col, 0) or 0)
            records.append(rec)

        return pd.DataFrame(records) if records else pd.DataFrame()
```

- [ ] **Step 4: Rodar testes**

```bash
py -m pytest tests/test_connectors.py -v
```
Esperado: `14 passed`

- [ ] **Step 5: Commit**

```bash
git add connectors/mysql.py tests/test_connectors.py
git commit -m "feat: add MySQLConnector"
```

---

## Task 6: PostgreSQLConnector

**Files:**
- Create: `connectors/postgresql.py`
- Modify: `tests/test_connectors.py`

- [ ] **Step 1: Adicionar teste**

```python
# Adicionar ao final de tests/test_connectors.py
from connectors.postgresql import PostgreSQLConnector


def test_postgresql_connector_missing_dep_message(monkeypatch):
    import builtins
    real_import = builtins.__import__

    def mock_import(name, *args, **kwargs):
        if name == 'psycopg2':
            raise ImportError('No module named psycopg2')
        return real_import(name, *args, **kwargs)

    monkeypatch.setattr(builtins, '__import__', mock_import)
    conn = PostgreSQLConnector(
        config={'host': 'localhost', 'port': 5432, 'database': 'db',
                'user': 'u', 'password': 'p', 'query': 'SELECT * FROM comissoes'},
        schema=_SCHEMA,
    )
    err = conn.test_connection()
    assert 'psycopg2' in err
```

- [ ] **Step 2: Rodar para confirmar falha**

```bash
py -m pytest tests/test_connectors.py::test_postgresql_connector_missing_dep_message -v
```
Esperado: `ImportError`

- [ ] **Step 3: Criar `connectors/postgresql.py`**

```python
# connectors/postgresql.py
import pandas as pd
from connectors.base import BaseConnector, _period_to_sql

_DEP_MSG = 'psycopg2-binary não instalado. Execute: py -m pip install psycopg2-binary'


class PostgreSQLConnector(BaseConnector):

    def _get_conn(self):
        try:
            import psycopg2
            import psycopg2.extras
        except ImportError:
            raise ImportError(_DEP_MSG)
        return psycopg2.connect(
            host=self.config['host'],
            port=int(self.config.get('port', 5432)),
            dbname=self.config['database'],
            user=self.config['user'],
            password=self.config['password'],
            connect_timeout=5,
        )

    def test_connection(self) -> str:
        try:
            conn = self._get_conn()
            conn.close()
            return ''
        except ImportError:
            return _DEP_MSG
        except Exception as e:
            return str(e)

    def load(self) -> pd.DataFrame:
        import psycopg2.extras
        conn = self._get_conn()
        cursor = conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor)
        cursor.execute(self.config.get('query', 'SELECT * FROM comissoes'))
        rows = cursor.fetchall()
        cursor.close()
        conn.close()

        periods = self.schema.get('period_columns', [])
        companies = self.schema.get('companies', ['JURATOYS', 'MAPED'])
        records = []
        for row in rows:
            row = dict(row)
            empresa = str(row.get('empresa', '') or '')
            if empresa not in companies:
                continue
            valor = float(row.get('valor', 0) or 0)
            if valor == 0:
                continue
            raw_pct = float(row.get('comissao_pct', 0) or 0)
            comissao_pct = round(raw_pct * 100) if raw_pct <= 1.0 else int(raw_pct)
            rec = {
                'cliente': str(row.get('cliente', '') or '').strip(),
                'data_pedido': row.get('data_pedido'),
                'valor': valor,
                'faturado': float(row.get('faturado', 0) or 0),
                'saldo': float(row.get('saldo', 0) or 0),
                'total_faturado': float(row.get('total_faturado', 0) or 0),
                'comissao_pct': comissao_pct,
                'valor_comissao': float(row.get('valor_comissao', 0) or 0),
                'empresa': empresa,
                'faturado_status': row.get('faturado_status'),
                'faturamento': row.get('faturamento'),
                'parcelas': row.get('parcelas'),
            }
            for period in periods:
                sql_col = _period_to_sql(period)
                rec[period] = float(row.get(sql_col, 0) or 0)
            records.append(rec)

        return pd.DataFrame(records) if records else pd.DataFrame()
```

- [ ] **Step 4: Rodar testes**

```bash
py -m pytest tests/test_connectors.py -v
```
Esperado: `15 passed`

- [ ] **Step 5: Commit**

```bash
git add connectors/postgresql.py tests/test_connectors.py
git commit -m "feat: add PostgreSQLConnector"
```

---

## Task 7: CSVConnector + sample_data.csv

**Files:**
- Create: `sample_data.csv`
- Create: `connectors/csv_connector.py`
- Modify: `tests/test_connectors.py`

- [ ] **Step 1: Criar `sample_data.csv` com dados fictícios**

```csv
cliente,data_pedido,valor,faturado,saldo,total_faturado,comissao_pct,valor_comissao,empresa,faturado_status,faturamento,parcelas,MAIO/25,JUNHO/25,JULHO/25,AGOSTO/25,SETEMBRO/25,OUTUBRO/25,NOVEMBRO/25,DEZEMBRO/25,JAN/26,FEV/26,MARÇO/26,ABRIL/26,MAIO/26,JUNHO/26
PAPELARIA ALPHA,2025-05-01,8000.0,8000.0,0.0,8000.0,8,640.0,JURATOYS,SIM,2025-05-10,1,640.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0
LIVRARIA BETA,2025-05-03,5000.0,5000.0,0.0,5000.0,7,350.0,JURATOYS,SIM,2025-05-15,1,350.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0
BAZAR GAMMA,2025-05-05,12000.0,0.0,12000.0,0.0,6,720.0,MAPED,NAO,,2,0.0,360.0,360.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0
ESCOLA DELTA,2025-05-07,3000.0,3000.0,0.0,3000.0,5,150.0,MAPED,SIM,2025-05-20,1,150.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0
DISTRIBUIDORA EPSILON,2025-05-10,20000.0,10000.0,10000.0,10000.0,8,1600.0,JURATOYS,PARCIAL,2025-05-25,3,0.0,533.0,533.0,534.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0,0.0
```

- [ ] **Step 2: Adicionar testes**

```python
# Adicionar ao final de tests/test_connectors.py
import os as _os
from connectors.csv_connector import CSVConnector

_CSV_PATH = _os.path.join(_os.path.dirname(_os.path.dirname(__file__)), 'sample_data.csv')


def test_csv_connector_loads_sample_data():
    conn = CSVConnector(config={'path': _CSV_PATH, 'separator': ','}, schema=_SCHEMA)
    df = conn.load()
    assert not df.empty
    assert 'empresa' in df.columns
    assert 'valor' in df.columns
    assert set(df['empresa'].unique()).issubset({'JURATOYS', 'MAPED'})


def test_csv_connector_test_connection_ok():
    conn = CSVConnector(config={'path': _CSV_PATH, 'separator': ','}, schema=_SCHEMA)
    assert conn.test_connection() == ''


def test_csv_connector_missing_file():
    conn = CSVConnector(config={'path': '/nao/existe.csv', 'separator': ','}, schema=_SCHEMA)
    assert conn.test_connection() != ''
```

- [ ] **Step 3: Rodar para confirmar falha**

```bash
py -m pytest tests/test_connectors.py::test_csv_connector_loads_sample_data -v
```
Esperado: `ImportError`

- [ ] **Step 4: Criar `connectors/csv_connector.py`**

```python
# connectors/csv_connector.py
import os
import pandas as pd
from connectors.base import BaseConnector


class CSVConnector(BaseConnector):

    def test_connection(self) -> str:
        path = self.config.get('path', '')
        if not path:
            return 'Caminho do CSV não configurado.'
        if not os.path.exists(path):
            return f'Arquivo CSV não encontrado: {path}'
        return ''

    def load(self) -> pd.DataFrame:
        path = self.config.get('path', '')
        sep = self.config.get('separator', ',')
        companies = self.schema.get('companies', ['JURATOYS', 'MAPED'])
        company_col = self.schema.get('company_column', 'empresa')
        value_col = self.schema.get('value_column', 'valor')

        if not os.path.exists(path):
            raise FileNotFoundError(f'Arquivo CSV não encontrado: {path}')

        df = pd.read_csv(path, sep=sep, dtype={value_col: float})
        df = df[df[company_col].isin(companies)].reset_index(drop=True)
        df = df[df[value_col] > 0].reset_index(drop=True)
        return df
```

- [ ] **Step 5: Rodar testes**

```bash
py -m pytest tests/test_connectors.py -v
```
Esperado: `18 passed`

- [ ] **Step 6: Commit**

```bash
git add connectors/csv_connector.py sample_data.csv tests/test_connectors.py
git commit -m "feat: add CSVConnector and sample_data.csv"
```

---

## Task 8: GoogleSheetsConnector

**Files:**
- Create: `connectors/google_sheets.py`
- Modify: `tests/test_connectors.py`

- [ ] **Step 1: Adicionar teste de dependência**

```python
# Adicionar ao final de tests/test_connectors.py
from connectors.google_sheets import GoogleSheetsConnector


def test_google_sheets_missing_dep_message(monkeypatch):
    import builtins
    real_import = builtins.__import__

    def mock_import(name, *args, **kwargs):
        if name in ('gspread', 'google.oauth2.service_account'):
            raise ImportError('No module named gspread')
        return real_import(name, *args, **kwargs)

    monkeypatch.setattr(builtins, '__import__', mock_import)
    conn = GoogleSheetsConnector(
        config={'spreadsheet_id': 'abc', 'sheet_name': 'Plan1', 'credentials_file': 'cred.json'},
        schema=_SCHEMA,
    )
    err = conn.test_connection()
    assert 'gspread' in err
```

- [ ] **Step 2: Rodar para confirmar falha**

```bash
py -m pytest tests/test_connectors.py::test_google_sheets_missing_dep_message -v
```
Esperado: `ImportError`

- [ ] **Step 3: Criar `connectors/google_sheets.py`**

```python
# connectors/google_sheets.py
import os
import pandas as pd
from connectors.base import BaseConnector

_DEP_MSG = (
    'gspread ou google-auth não instalados. '
    'Execute: py -m pip install gspread google-auth'
)


class GoogleSheetsConnector(BaseConnector):

    def _get_client(self):
        try:
            import gspread
            from google.oauth2.service_account import Credentials
        except ImportError:
            raise ImportError(_DEP_MSG)
        creds_file = self.config.get('credentials_file', 'credentials.json')
        if not os.path.exists(creds_file):
            raise FileNotFoundError(
                f'Arquivo de credenciais não encontrado: {creds_file}\n'
                'Baixe o JSON de credenciais da Google Cloud Console e coloque na pasta do projeto.'
            )
        scopes = ['https://spreadsheets.google.com/feeds', 'https://www.googleapis.com/auth/drive']
        creds = Credentials.from_service_account_file(creds_file, scopes=scopes)
        return gspread.authorize(creds)

    def test_connection(self) -> str:
        try:
            client = self._get_client()
            spreadsheet_id = self.config.get('spreadsheet_id', '')
            client.open_by_key(spreadsheet_id)
            return ''
        except ImportError:
            return _DEP_MSG
        except Exception as e:
            return str(e)

    def load(self) -> pd.DataFrame:
        client = self._get_client()
        spreadsheet_id = self.config.get('spreadsheet_id', '')
        sheet_name = self.config.get('sheet_name', 'Planilha1')

        spreadsheet = client.open_by_key(spreadsheet_id)
        worksheet = spreadsheet.worksheet(sheet_name)
        records = worksheet.get_all_records()

        if not records:
            return pd.DataFrame()

        df = pd.DataFrame(records)
        companies = self.schema.get('companies', ['JURATOYS', 'MAPED'])
        company_col = self.schema.get('company_column', 'empresa')
        value_col = self.schema.get('value_column', 'valor')

        if company_col in df.columns:
            df = df[df[company_col].isin(companies)].reset_index(drop=True)
        if value_col in df.columns:
            df[value_col] = pd.to_numeric(df[value_col], errors='coerce').fillna(0)
            df = df[df[value_col] > 0].reset_index(drop=True)

        return df
```

- [ ] **Step 4: Rodar testes**

```bash
py -m pytest tests/test_connectors.py -v
```
Esperado: `19 passed`

- [ ] **Step 5: Commit**

```bash
git add connectors/google_sheets.py tests/test_connectors.py
git commit -m "feat: add GoogleSheetsConnector"
```

---

## Task 9: APIRESTConnector

**Files:**
- Create: `connectors/api_rest.py`
- Modify: `tests/test_connectors.py`

- [ ] **Step 1: Adicionar teste com mock HTTP**

```python
# Adicionar ao final de tests/test_connectors.py
from unittest.mock import patch, MagicMock
from connectors.api_rest import APIRESTConnector


def test_api_rest_connector_loads_json():
    mock_response = MagicMock()
    mock_response.status_code = 200
    mock_response.json.return_value = {
        'data': [
            {'empresa': 'JURATOYS', 'valor': 5000.0, 'comissao_pct': 8,
             'valor_comissao': 400.0, 'cliente': 'CLI A', 'faturado': 5000.0,
             'saldo': 0.0, 'total_faturado': 5000.0},
        ]
    }

    with patch('requests.request', return_value=mock_response):
        conn = APIRESTConnector(
            config={'url': 'http://api.exemplo.com/comissoes', 'method': 'GET',
                    'headers': {}, 'data_path': 'data'},
            schema=_SCHEMA,
        )
        df = conn.load()

    assert len(df) == 1
    assert df.iloc[0]['empresa'] == 'JURATOYS'


def test_api_rest_connector_missing_dep(monkeypatch):
    import builtins
    real_import = builtins.__import__

    def mock_import(name, *args, **kwargs):
        if name == 'requests':
            raise ImportError('No module named requests')
        return real_import(name, *args, **kwargs)

    monkeypatch.setattr(builtins, '__import__', mock_import)
    conn = APIRESTConnector(
        config={'url': 'http://api.exemplo.com/data', 'method': 'GET', 'headers': {}, 'data_path': 'data'},
        schema=_SCHEMA,
    )
    err = conn.test_connection()
    assert 'requests' in err
```

- [ ] **Step 2: Rodar para confirmar falha**

```bash
py -m pytest tests/test_connectors.py::test_api_rest_connector_loads_json -v
```
Esperado: `ImportError`

- [ ] **Step 3: Criar `connectors/api_rest.py`**

```python
# connectors/api_rest.py
import pandas as pd
from connectors.base import BaseConnector

_DEP_MSG = 'requests não instalado. Execute: py -m pip install requests'


class APIRESTConnector(BaseConnector):

    def _get_requests(self):
        try:
            import requests
            return requests
        except ImportError:
            raise ImportError(_DEP_MSG)

    def test_connection(self) -> str:
        try:
            requests = self._get_requests()
        except ImportError:
            return _DEP_MSG
        url = self.config.get('url', '')
        if not url:
            return 'URL da API não configurada.'
        try:
            r = requests.request(
                method=self.config.get('method', 'GET'),
                url=url,
                headers=self.config.get('headers', {}),
                timeout=5,
            )
            if r.status_code >= 400:
                return f'HTTP {r.status_code}: {r.text[:200]}'
            return ''
        except Exception as e:
            return str(e)

    def load(self) -> pd.DataFrame:
        requests = self._get_requests()
        url = self.config.get('url', '')
        if not url:
            raise ValueError('URL da API não configurada em config.json.')

        r = requests.request(
            method=self.config.get('method', 'GET'),
            url=url,
            headers=self.config.get('headers', {}),
            timeout=30,
        )
        r.raise_for_status()

        data = r.json()
        data_path = self.config.get('data_path', '')
        if data_path and isinstance(data, dict):
            for key in data_path.split('.'):
                data = data[key]

        df = pd.DataFrame(data) if data else pd.DataFrame()
        if df.empty:
            return df

        companies = self.schema.get('companies', ['JURATOYS', 'MAPED'])
        company_col = self.schema.get('company_column', 'empresa')
        value_col = self.schema.get('value_column', 'valor')

        if company_col in df.columns:
            df = df[df[company_col].isin(companies)].reset_index(drop=True)
        if value_col in df.columns:
            df[value_col] = pd.to_numeric(df[value_col], errors='coerce').fillna(0)
            df = df[df[value_col] > 0].reset_index(drop=True)

        return df
```

- [ ] **Step 4: Rodar testes**

```bash
py -m pytest tests/test_connectors.py -v
```
Esperado: `21 passed`

- [ ] **Step 5: Atualizar `connectors/__init__.py`**

```python
# connectors/__init__.py
from connectors.excel import ExcelConnector
from connectors.sqlite import SQLiteConnector
from connectors.mysql import MySQLConnector
from connectors.postgresql import PostgreSQLConnector
from connectors.csv_connector import CSVConnector
from connectors.google_sheets import GoogleSheetsConnector
from connectors.api_rest import APIRESTConnector

CONNECTOR_MAP = {
    'excel': ExcelConnector,
    'sqlite': SQLiteConnector,
    'mysql': MySQLConnector,
    'postgresql': PostgreSQLConnector,
    'csv': CSVConnector,
    'google_sheets': GoogleSheetsConnector,
    'api_rest': APIRESTConnector,
}
```

- [ ] **Step 6: Commit**

```bash
git add connectors/ tests/test_connectors.py
git commit -m "feat: add APIRESTConnector and finalize CONNECTOR_MAP"
```

---

## Task 10: Refatorar data_loader.py

**Files:**
- Modify: `data_loader.py`
- Modify: `tests/conftest.py`

- [ ] **Step 1: Rodar os 21 testes existentes para confirmar todos passam antes de mudar**

```bash
py -m pytest tests/ -v --ignore=tests/test_connectors.py
```
Esperado: `21 passed`

- [ ] **Step 2: Substituir `data_loader.py` pelo orquestrador fino**

```python
# data_loader.py
import json
import logging
import os
from collections import defaultdict

import pandas as pd

from connectors import CONNECTOR_MAP

logger = logging.getLogger(__name__)

# ── Constantes de backward-compat (mantidas para testes existentes) ───────────
MONTHS = [
    'MAIO/25', 'JUNHO/25', 'JULHO/25', 'AGOSTO/25', 'SETEMBRO/25',
    'OUTUBRO/25', 'NOVEMBRO/25', 'DEZEMBRO/25', 'JAN/26', 'FEV/26',
    'MARÇO/26', 'ABRIL/26', 'MAIO/26', 'JUNHO/26',
]
COMPANIES = ('JURATOYS', 'MAPED')
EXCEL_PATH = r'./sample_data.xlsx'
SHEET_NAME = 'Planilha1'

CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'config.json')

_DEFAULT_SCHEMA = {
    'companies': list(COMPANIES),
    'company_column': 'empresa',
    'value_column': 'valor',
    'commission_pct_column': 'comissao_pct',
    'commission_val_column': 'valor_comissao',
    'client_column': 'cliente',
    'billed_column': 'faturado',
    'balance_column': 'saldo',
    'total_billed_column': 'total_faturado',
    'period_columns': MONTHS,
}

_DEFAULT_CONFIG = {
    'source': 'excel',
    'schema': _DEFAULT_SCHEMA,
    'excel': {'path': EXCEL_PATH, 'sheet': SHEET_NAME},
    'sqlite': {'path': os.path.join(os.path.dirname(os.path.abspath(__file__)), 'banco_comissoes.db')},
    'mysql': {'host': 'localhost', 'port': 3306, 'database': '', 'user': '', 'password': '', 'query': 'SELECT * FROM comissoes'},
    'postgresql': {'host': 'localhost', 'port': 5432, 'database': '', 'user': '', 'password': '', 'query': 'SELECT * FROM comissoes'},
    'csv': {'path': './sample_data.csv', 'separator': ','},
    'google_sheets': {'spreadsheet_id': '', 'sheet_name': 'Planilha1', 'credentials_file': 'credentials.json'},
    'api_rest': {'url': '', 'method': 'GET', 'headers': {}, 'data_path': 'data'},
}


# ── Config ────────────────────────────────────────────────────────────────────

def load_config() -> dict:
    if os.path.exists(CONFIG_PATH):
        with open(CONFIG_PATH, 'r', encoding='utf-8') as f:
            cfg = json.load(f)
        for k, v in _DEFAULT_CONFIG.items():
            cfg.setdefault(k, v)
        cfg.setdefault('schema', _DEFAULT_SCHEMA)
        return cfg
    return _DEFAULT_CONFIG.copy()


def save_config(config: dict) -> None:
    with open(CONFIG_PATH, 'w', encoding='utf-8') as f:
        json.dump(config, f, indent=2, ensure_ascii=False)


def test_mysql_connection(cfg: dict) -> str:
    from connectors.mysql import MySQLConnector
    conn = MySQLConnector(config=cfg, schema={})
    return conn.test_connection()


def test_postgresql_connection(cfg: dict) -> str:
    from connectors.postgresql import PostgreSQLConnector
    conn = PostgreSQLConnector(config=cfg, schema={})
    return conn.test_connection()


# ── Builder genérico ──────────────────────────────────────────────────────────

def _build_result(df: pd.DataFrame, schema: dict,
                  kpis: dict | None = None,
                  monthly_totals: dict | None = None) -> dict:
    companies = schema.get('companies', list(COMPANIES))
    periods = schema.get('period_columns', MONTHS)
    company_col = schema.get('company_column', 'empresa')
    value_col = schema.get('value_column', 'valor')
    commission_val_col = schema.get('commission_val_column', 'valor_comissao')
    commission_pct_col = schema.get('commission_pct_column', 'comissao_pct')

    if not df.empty and company_col in df.columns:
        df = df[df[company_col].isin(companies)].reset_index(drop=True)

    _empty_cols = [
        'cliente', 'data_pedido', 'valor', 'faturado', 'saldo', 'total_faturado',
        'comissao_pct', 'valor_comissao', 'empresa', 'faturado_status', 'faturamento', 'parcelas',
    ] + periods

    if df.empty:
        df = pd.DataFrame(columns=_empty_cols)

    # Compute KPIs from df if not provided
    if kpis is None:
        kpis = {
            'total_vendido': float(df[value_col].sum()) if value_col in df.columns else 0.0,
            'total_faturado': float(df['total_faturado'].sum()) if 'total_faturado' in df.columns else 0.0,
            'saldo_receber': float(df['saldo'].sum()) if 'saldo' in df.columns else 0.0,
            'total_comissao': float(df[commission_val_col].sum()) if commission_val_col in df.columns else 0.0,
        }

    # Compute monthly totals from df if not provided
    if monthly_totals is None:
        monthly_totals = {
            p: float(df[p].sum()) if p in df.columns else 0.0
            for p in periods
        }

    # Per-company DataFrames and monthly data
    df_by_company = {}
    monthly_by_company = {}
    for company in companies:
        cdf = df[df[company_col] == company].reset_index(drop=True) if not df.empty and company_col in df.columns else pd.DataFrame(columns=_empty_cols)
        df_by_company[company] = cdf
        monthly_by_company[company] = {
            p: float(cdf[p].sum()) if p in cdf.columns else 0.0
            for p in periods
        }

    # by_rate
    by_rate: dict = defaultdict(lambda: {'count': 0, 'valor': 0.0, 'comissao': 0.0})
    if not df.empty and commission_pct_col in df.columns:
        for _, row in df.iterrows():
            pct = row[commission_pct_col]
            by_rate[pct]['count'] += 1
            by_rate[pct]['valor'] += row.get(value_col, 0)
            by_rate[pct]['comissao'] += row.get(commission_val_col, 0)

    result = {
        'kpis': kpis,
        'monthly_totals': monthly_totals,
        'monthly_by_company': monthly_by_company,
        'by_rate': dict(by_rate),
        'df': df,
        'df_by_company': df_by_company,
        'companies': companies,
        'periods': periods,
        'num_clients': len(df),
    }

    # Backward-compat aliases (mantidas enquanto dashboard.py usa nomes hardcoded)
    result['df_juratoys'] = df_by_company.get('JURATOYS', pd.DataFrame(columns=_empty_cols))
    result['df_maped'] = df_by_company.get('MAPED', pd.DataFrame(columns=_empty_cols))
    result['monthly_juratoys'] = monthly_by_company.get('JURATOYS', {p: 0.0 for p in periods})
    result['monthly_maped'] = monthly_by_company.get('MAPED', {p: 0.0 for p in periods})

    return result


# ── Ponto de entrada ──────────────────────────────────────────────────────────

def load_data(path: str = None, sheet: str = None) -> dict:
    cfg = load_config()
    schema = cfg.get('schema', _DEFAULT_SCHEMA)

    if path is not None:
        from connectors.excel import ExcelConnector
        excel_cfg = {'path': path, 'sheet': sheet or SHEET_NAME}
        connector = ExcelConnector(config=excel_cfg, schema=schema)
        df = connector.load()
        kpis = connector.load_kpis(df)
        monthly_totals = connector.load_monthly_totals(df)
        return _build_result(df, schema, kpis, monthly_totals)

    source = cfg.get('source', 'excel')
    ConnectorClass = CONNECTOR_MAP.get(source)
    if ConnectorClass is None:
        raise ValueError(f"Fonte de dados desconhecida: '{source}'. Válidas: {list(CONNECTOR_MAP)}")

    source_cfg = cfg.get(source, {})
    connector = ConnectorClass(config=source_cfg, schema=schema)
    df = connector.load()
    kpis = connector.load_kpis(df)
    monthly_totals = connector.load_monthly_totals(df)
    return _build_result(df, schema, kpis, monthly_totals)
```

- [ ] **Step 3: Atualizar `tests/conftest.py` — remover import de MONTHS, usar lista local**

```python
# tests/conftest.py
import pytest
import openpyxl
from datetime import datetime

MONTHS = [
    'MAIO/25', 'JUNHO/25', 'JULHO/25', 'AGOSTO/25', 'SETEMBRO/25',
    'OUTUBRO/25', 'NOVEMBRO/25', 'DEZEMBRO/25', 'JAN/26', 'FEV/26',
    'MARÇO/26', 'ABRIL/26', 'MAIO/26', 'JUNHO/26',
]

HEADER = [
    'CLIENTE', 'DATA PEDIDO', 'VALOR', 'FATURADO', 'SALDO', 'DATA DO SALDO',
    'TOTAL FATURADO', 'COMISSÃO %', 'VALOR COMISSÃO', 'EMPRESA', 'FATURADO?',
    'FATURAMENTO', 'PARCELAS',
] + MONTHS


@pytest.fixture
def sample_excel(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Planilha1'
    ws.append(HEADER)

    row_j = ['CLIENTE A', datetime(2025, 4, 1), 10000.0, None, None, None,
              0, 0.08, 800.0, 'JURATOYS', 'SIM', datetime(2025, 4, 10), 2]
    row_j += [None, 400.0, 400.0] + [None] * 11
    ws.append(row_j)

    row_m7 = ['CLIENTE B', datetime(2025, 4, 2), 5000.0, 5000.0, 0.0, None,
               5000.0, 0.07, 350.0, 'MAPED', 'SIM', datetime(2025, 4, 15), 1]
    row_m7 += [350.0] + [None] * 13
    ws.append(row_m7)

    row_m4 = ['CLIENTE C', datetime(2025, 4, 3), 2000.0, 2000.0, 0.0, None,
               2000.0, 0.04, 80.0, 'MAPED', 'SIM', datetime(2025, 4, 20), 1]
    row_m4 += [80.0] + [None] * 13
    ws.append(row_m4)

    total = ['TOTAL', None, 17000.0, 7000.0, 0.0, None, 7000.0, None, 1230.0,
             None, None, None, 'TOTAL BRUTO']
    total += [430.0, 400.0, 400.0] + [None] * 11
    ws.append(total)

    path = str(tmp_path / 'test.xlsx')
    wb.save(path)
    return path


@pytest.fixture
def sample_kpis():
    return {
        'total_vendido': 17000.0,
        'total_faturado': 7000.0,
        'saldo_receber': 0.0,
        'total_comissao': 1230.0,
    }


@pytest.fixture
def sample_monthly():
    base = {m: 0.0 for m in MONTHS}
    base['MAIO/25'] = 430.0
    base['JUNHO/25'] = 400.0
    base['JULHO/25'] = 400.0
    return base


@pytest.fixture
def sample_monthly_juratoys():
    base = {m: 0.0 for m in MONTHS}
    base['JUNHO/25'] = 400.0
    base['JULHO/25'] = 400.0
    return base


@pytest.fixture
def sample_monthly_maped():
    base = {m: 0.0 for m in MONTHS}
    base['MAIO/25'] = 430.0
    return base


@pytest.fixture
def sample_by_rate():
    return {
        4: {'count': 1, 'valor': 2000.0, 'comissao': 80.0},
        7: {'count': 1, 'valor': 5000.0, 'comissao': 350.0},
        8: {'count': 1, 'valor': 10000.0, 'comissao': 800.0},
    }
```

- [ ] **Step 4: Atualizar `tests/test_data_loader.py` — remover import MONTHS/COMPANIES**

```python
# tests/test_data_loader.py
import pytest
from data_loader import load_data


def test_load_kpis(sample_excel):
    result = load_data(sample_excel)
    assert result['kpis']['total_vendido'] == pytest.approx(17000.0)
    assert result['kpis']['total_faturado'] == pytest.approx(7000.0)
    assert result['kpis']['saldo_receber'] == pytest.approx(0.0)
    assert result['kpis']['total_comissao'] == pytest.approx(1230.0)


def test_load_monthly_totals(sample_excel):
    result = load_data(sample_excel)
    assert result['monthly_totals']['MAIO/25'] == pytest.approx(430.0)
    assert result['monthly_totals']['JUNHO/25'] == pytest.approx(400.0)
    assert result['monthly_totals']['JULHO/25'] == pytest.approx(400.0)
    assert result['monthly_totals']['AGOSTO/25'] == pytest.approx(0.0)


def test_load_dataframes(sample_excel):
    result = load_data(sample_excel)
    assert len(result['df']) == 3
    assert len(result['df_juratoys']) == 1
    assert len(result['df_maped']) == 2


def test_load_monthly_juratoys(sample_excel):
    result = load_data(sample_excel)
    assert result['monthly_juratoys']['JUNHO/25'] == pytest.approx(400.0)
    assert result['monthly_juratoys']['JULHO/25'] == pytest.approx(400.0)
    assert result['monthly_juratoys']['MAIO/25'] == pytest.approx(0.0)


def test_load_monthly_maped(sample_excel):
    result = load_data(sample_excel)
    assert result['monthly_maped']['MAIO/25'] == pytest.approx(430.0)
    assert result['monthly_maped']['JUNHO/25'] == pytest.approx(0.0)


def test_load_by_rate(sample_excel):
    result = load_data(sample_excel)
    assert 8 in result['by_rate']
    assert result['by_rate'][8]['count'] == 1
    assert result['by_rate'][8]['valor'] == pytest.approx(10000.0)
    assert result['by_rate'][4]['comissao'] == pytest.approx(80.0)


def test_num_clients(sample_excel):
    result = load_data(sample_excel)
    assert result['num_clients'] == 3


def test_load_returns_companies_and_periods(sample_excel):
    result = load_data(sample_excel)
    assert 'companies' in result
    assert 'periods' in result
    assert 'JURATOYS' in result['companies']
    assert 'MAIO/25' in result['periods']


def test_load_df_by_company(sample_excel):
    result = load_data(sample_excel)
    assert 'df_by_company' in result
    assert 'JURATOYS' in result['df_by_company']
    assert len(result['df_by_company']['JURATOYS']) == 1
```

- [ ] **Step 5: Rodar todos os testes**

```bash
py -m pytest tests/ -v
```
Esperado: `30+ passed`, 0 falhas

- [ ] **Step 6: Commit**

```bash
git add data_loader.py tests/conftest.py tests/test_data_loader.py
git commit -m "refactor: data_loader becomes thin orchestrator with generic schema"
```

---

## Task 11: Atualizar charts.py

**Files:**
- Modify: `charts.py`
- Modify: `tests/test_charts.py`

- [ ] **Step 1: Rodar tests/test_charts.py antes de mudar**

```bash
py -m pytest tests/test_charts.py -v
```
Esperado: `8 passed`

- [ ] **Step 2: Substituir `charts.py`**

```python
# charts.py
import plotly.graph_objects as go
import pandas as pd

BLUE   = '#4F8EF7'
PURPLE = '#7C3AED'
PEAK   = '#F59E0B'

_DARK  = dict(bg='#1A1F2E', paper='#0D1117', grid='#2D3748', text='#E2E8F0')
_LIGHT = dict(bg='#FFFFFF',  paper='#F8FAFC', grid='#E2E8F0', text='#1E293B')

_DEFAULT_PERIODS = [
    'MAIO/25', 'JUNHO/25', 'JULHO/25', 'AGOSTO/25', 'SETEMBRO/25',
    'OUTUBRO/25', 'NOVEMBRO/25', 'DEZEMBRO/25', 'JAN/26', 'FEV/26',
    'MARÇO/26', 'ABRIL/26', 'MAIO/26', 'JUNHO/26',
]

_EMPRESA_COLORS = {'JURATOYS': BLUE, 'MAPED': PURPLE}
_COLOR_PALETTE = [BLUE, PURPLE, '#10B981', '#F59E0B', '#EF4444', '#06B6D4']


def _company_color(empresa: str, idx: int = 0) -> str:
    return _EMPRESA_COLORS.get(empresa, _COLOR_PALETTE[idx % len(_COLOR_PALETTE)])


def _theme(dark: bool) -> dict:
    return _DARK if dark else _LIGHT


def _layout(dark: bool = True, **extra) -> dict:
    t = _theme(dark)
    base = dict(
        paper_bgcolor=t['paper'],
        plot_bgcolor=t['bg'],
        font=dict(color=t['text'], family='Arial'),
        margin=dict(l=40, r=20, t=50, b=70),
        xaxis=dict(gridcolor=t['grid'], tickfont=dict(color=t['text'])),
        yaxis=dict(gridcolor=t['grid'], tickfont=dict(color=t['text'])),
    )
    base.update(extra)
    return base


def _hoverstyle(dark: bool = True) -> dict:
    t = _theme(dark)
    bg = 'rgba(26,31,46,0.95)' if dark else 'rgba(255,255,255,0.97)'
    return dict(bgcolor=bg, bordercolor=BLUE, font=dict(color=t['text'], size=12))


def _brl(v: float) -> str:
    return f'R$ {v:,.2f}'.replace(',', 'X').replace('.', ',').replace('X', '.')


def _brl_k(v: float) -> str:
    return f'R$ {v:,.0f}'.replace(',', 'X').replace('.', ',').replace('X', '.')


def _peak_colors(values: list, base: str) -> list:
    max_val = max(values) if values else 0
    if max_val == 0:
        return [base] * len(values)
    return [PEAK if v == max_val else base for v in values]


def chart_monthly_totals(monthly_totals: dict, dark: bool = True, periods: list = None) -> go.Figure:
    _periods = periods or _DEFAULT_PERIODS
    values = [monthly_totals.get(m, 0) for m in _periods]
    fig = go.Figure(go.Bar(
        x=_periods, y=values,
        marker_color=_peak_colors(values, BLUE),
        text=[_brl_k(v) if v > 0 else '' for v in values],
        textposition='outside',
        textfont=dict(color=_theme(dark)['text'], size=9),
        customdata=[_brl(v) for v in values],
        hovertemplate='<b>%{x}</b><br>Comissão: %{customdata}<extra></extra>',
        hoverlabel=_hoverstyle(dark),
    ))
    fig.update_layout(**_layout(dark),
                      title=dict(text='Comissões por Mês — Total',
                                 font=dict(color=_theme(dark)['text'], size=14)))
    fig.update_xaxes(tickangle=-45)
    return fig


def chart_empresa_donut(df: pd.DataFrame, dark: bool = True) -> go.Figure:
    by_emp = df.groupby('empresa')['valor'].sum().reset_index()
    colors = [_company_color(e, i) for i, e in enumerate(by_emp['empresa'])]
    custom = [_brl(v) for v in by_emp['valor']]
    fig = go.Figure(go.Pie(
        labels=by_emp['empresa'], values=by_emp['valor'],
        hole=0.55,
        marker=dict(colors=colors),
        textfont=dict(color=_theme(dark)['text']),
        customdata=custom,
        hovertemplate='<b>%{label}</b><br>%{customdata}<br>%{percent}<extra></extra>',
        hoverlabel=_hoverstyle(dark),
    ))
    fig.update_layout(**_layout(dark),
                      title=dict(text='Vendas por Empresa',
                                 font=dict(color=_theme(dark)['text'], size=14)))
    return fig


def chart_by_rate(by_rate: dict, dark: bool = True) -> go.Figure:
    rates = sorted(by_rate.keys())
    labels = [f'{r}%' for r in rates]
    valores = [by_rate[r]['valor'] for r in rates]
    comissoes = [by_rate[r]['comissao'] for r in rates]
    cdata_v = [[lbl, _brl(v)] for lbl, v in zip(labels, valores)]
    cdata_c = [[lbl, _brl(c)] for lbl, c in zip(labels, comissoes)]
    fig = go.Figure([
        go.Bar(name='Valor Vendido', x=labels, y=valores, marker_color=BLUE,
               customdata=cdata_v,
               hovertemplate='<b>Comissão %{customdata[0]}</b><br>Valor Vendido: %{customdata[1]}<extra></extra>',
               hoverlabel=_hoverstyle(dark)),
        go.Bar(name='Valor Comissão', x=labels, y=comissoes, marker_color=PURPLE,
               customdata=cdata_c,
               hovertemplate='<b>Comissão %{customdata[0]}</b><br>Valor Comissão: %{customdata[1]}<extra></extra>',
               hoverlabel=_hoverstyle(dark)),
    ])
    fig.update_layout(**_layout(dark), barmode='group',
                      title=dict(text='Vendas e Comissão por % de Comissão',
                                 font=dict(color=_theme(dark)['text'], size=14)),
                      legend=dict(font=dict(color=_theme(dark)['text'])))
    return fig


def chart_monthly_empresa(monthly: dict, title: str, color: str, dark: bool = True, periods: list = None) -> go.Figure:
    _periods = periods or _DEFAULT_PERIODS
    values = [monthly.get(m, 0) for m in _periods]
    fig = go.Figure(go.Bar(
        x=_periods, y=values,
        marker_color=_peak_colors(values, color),
        text=[_brl_k(v) if v > 0 else '' for v in values],
        textposition='outside',
        textfont=dict(color=_theme(dark)['text'], size=9),
        customdata=[_brl(v) for v in values],
        hovertemplate='<b>%{x}</b><br>Comissão: %{customdata}<extra></extra>',
        hoverlabel=_hoverstyle(dark),
    ))
    fig.update_layout(**_layout(dark),
                      title=dict(text=f'Comissões por Mês — {title}',
                                 font=dict(color=_theme(dark)['text'], size=14)))
    fig.update_xaxes(tickangle=-45)
    return fig


def chart_top10(df: pd.DataFrame, empresa: str, dark: bool = True) -> go.Figure:
    top = df.nlargest(10, 'valor')[['cliente', 'valor']].copy()
    top['cliente'] = top['cliente'].str[:35]
    color = _company_color(empresa)
    valores = top['valor'].tolist()
    max_val = max(valores) if valores else 1
    t = _theme(dark)
    fig = go.Figure(go.Bar(
        x=valores, y=top['cliente'],
        orientation='h',
        marker_color=color,
        text=[_brl_k(v) for v in valores],
        textposition='inside',
        insidetextanchor='start',
        textfont=dict(color='white', size=9, family='Arial'),
        constraintext='none',
        customdata=[_brl(v) for v in valores],
        hovertemplate='<b>%{y}</b><br>Valor: %{customdata}<extra></extra>',
        hoverlabel=_hoverstyle(dark),
    ))
    ly = {**_layout(dark)}
    ly['yaxis'] = dict(autorange='reversed', gridcolor=t['grid'], tickfont=dict(color=t['text'], size=9))
    ly['xaxis'] = dict(gridcolor=t['grid'], tickfont=dict(color=t['text']), range=[0, max_val * 1.3])
    fig.update_layout(**ly,
                      title=dict(text=f'Top 10 Clientes — {empresa}',
                                 font=dict(color=t['text'], size=14)),
                      height=400)
    fig.update_traces(cliponaxis=False)
    return fig


def chart_maped_by_rate(df_maped: pd.DataFrame, dark: bool = True) -> go.Figure:
    return chart_taxa_empresa(df_maped, 'MAPED', dark)


def chart_taxa_empresa(df: pd.DataFrame, empresa: str, dark: bool = True) -> go.Figure:
    by_rate = df.groupby('comissao_pct')['valor'].sum().reset_index()
    by_rate['label'] = by_rate['comissao_pct'].astype(str) + '%'
    custom = [[lbl, _brl(v)] for lbl, v in zip(by_rate['label'], by_rate['valor'])]
    fig = go.Figure(go.Pie(
        labels=by_rate['label'], values=by_rate['valor'],
        hole=0.4,
        marker=dict(colors=[BLUE, PURPLE, '#10B981', '#F59E0B', '#EF4444']),
        textfont=dict(color=_theme(dark)['text']),
        customdata=custom,
        hovertemplate='<b>Comissão %{customdata[0]}</b><br>%{customdata[1]}<br>%{percent}<extra></extra>',
        hoverlabel=_hoverstyle(dark),
    ))
    fig.update_layout(**_layout(dark),
                      title=dict(text=f'{empresa} — Distribuição por % de Comissão',
                                 font=dict(color=_theme(dark)['text'], size=14)))
    return fig


def chart_monthly_comparison(monthly_by_company: dict, dark: bool = True, periods: list = None) -> go.Figure:
    """monthly_by_company: {'EMPRESA_A': {period: val, ...}, 'EMPRESA_B': {...}}"""
    _periods = periods or _DEFAULT_PERIODS
    t = _theme(dark)
    traces = []
    for i, (company, monthly) in enumerate(monthly_by_company.items()):
        vals = [monthly.get(m, 0) for m in _periods]
        color = _company_color(company, i)
        traces.append(go.Scatter(
            x=_periods, y=vals, mode='lines+markers', name=company,
            line=dict(color=color, width=2), marker=dict(size=6),
            customdata=[_brl(v) for v in vals],
            hovertemplate=f'<b>%{{x}}</b><br>{company}: %{{customdata}}<extra></extra>',
            hoverlabel=_hoverstyle(dark),
        ))
    fig = go.Figure(traces)
    ly = {**_layout(dark)}
    ly['xaxis'] = dict(tickangle=-45, gridcolor=t['grid'], tickfont=dict(color=t['text']))
    company_names = ' vs '.join(monthly_by_company.keys())
    fig.update_layout(**ly,
                      title=dict(text=f'Projeção Mensal — {company_names}',
                                 font=dict(color=t['text'], size=14)),
                      legend=dict(font=dict(color=t['text'])))
    return fig
```

- [ ] **Step 3: Atualizar `tests/test_charts.py` — nova assinatura de chart_monthly_comparison**

```python
# tests/test_charts.py
import plotly.graph_objects as go
import pytest
from charts import (
    chart_monthly_totals,
    chart_empresa_donut,
    chart_by_rate,
    chart_monthly_empresa,
    chart_top10,
    chart_maped_by_rate,
    chart_monthly_comparison,
)


def test_chart_monthly_totals_is_figure(sample_monthly):
    fig = chart_monthly_totals(sample_monthly)
    assert isinstance(fig, go.Figure)


def test_chart_monthly_totals_peak_highlighted(sample_monthly):
    fig = chart_monthly_totals(sample_monthly)
    colors = list(fig.data[0].marker.color)
    assert colors[0] != colors[1]


def test_chart_empresa_donut_is_figure(sample_excel):
    from data_loader import load_data
    data = load_data(sample_excel)
    fig = chart_empresa_donut(data['df'])
    assert isinstance(fig, go.Figure)


def test_chart_by_rate_has_two_traces(sample_by_rate):
    fig = chart_by_rate(sample_by_rate)
    assert isinstance(fig, go.Figure)
    assert len(fig.data) == 2


def test_chart_monthly_empresa_is_figure(sample_monthly_juratoys):
    fig = chart_monthly_empresa(sample_monthly_juratoys, 'JURATOYS', '#4F8EF7')
    assert isinstance(fig, go.Figure)


def test_chart_top10_is_figure(sample_excel):
    from data_loader import load_data
    data = load_data(sample_excel)
    fig = chart_top10(data['df_by_company']['JURATOYS'], 'JURATOYS')
    assert isinstance(fig, go.Figure)


def test_chart_maped_by_rate_is_figure(sample_excel):
    from data_loader import load_data
    data = load_data(sample_excel)
    fig = chart_maped_by_rate(data['df_by_company']['MAPED'])
    assert isinstance(fig, go.Figure)


def test_chart_monthly_comparison_has_two_traces(sample_monthly_juratoys, sample_monthly_maped):
    monthly_by_company = {'JURATOYS': sample_monthly_juratoys, 'MAPED': sample_monthly_maped}
    fig = chart_monthly_comparison(monthly_by_company)
    assert isinstance(fig, go.Figure)
    assert len(fig.data) == 2
```

- [ ] **Step 4: Rodar todos os testes**

```bash
py -m pytest tests/ -v
```
Esperado: todos passando

- [ ] **Step 5: Commit**

```bash
git add charts.py tests/test_charts.py
git commit -m "refactor: charts.py uses periods param and generic company colors"
```

---

## Task 12: Atualizar dashboard.py

**Files:**
- Modify: `dashboard.py`

- [ ] **Step 1: Atualizar imports e `render_fonte_dados()`**

Substituir a função `render_fonte_dados()` inteira por esta versão expandida com 7 conectores:

```python
# Novos imports no topo de dashboard.py (substituir bloco de imports existente)
import os
import datetime
import pandas as pd
import streamlit as st

from data_loader import (
    load_data, load_config, save_config,
    test_mysql_connection, test_postgresql_connection,
    MONTHS, EXCEL_PATH,
)
from charts import (
    chart_monthly_totals,
    chart_empresa_donut,
    chart_by_rate,
    chart_monthly_empresa,
    chart_top10,
    chart_taxa_empresa,
    chart_monthly_comparison,
)
from pdf_export import generate_pdf
from logo_utils import logo_to_bytes

LOGO_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'logo_wbl.png')
```

- [ ] **Step 2: Substituir `render_fonte_dados()` — adicionar todos os 7 conectores**

```python
def render_fonte_dados():
    cfg = load_config()
    source = cfg.get('source', 'sqlite')

    _OPTIONS = [
        '📄 Excel', '🗃️ SQLite', '🗄️ MySQL / MariaDB',
        '🐘 PostgreSQL', '📋 CSV', '📊 Google Sheets', '🌐 API REST',
    ]
    _SOURCE_MAP = {
        '📄 Excel': 'excel', '🗃️ SQLite': 'sqlite', '🗄️ MySQL / MariaDB': 'mysql',
        '🐘 PostgreSQL': 'postgresql', '📋 CSV': 'csv',
        '📊 Google Sheets': 'google_sheets', '🌐 API REST': 'api_rest',
    }
    _IDX = {v: i for i, v in enumerate(_SOURCE_MAP.values())}

    with st.expander('⚙️ Fonte de Dados', expanded=False):
        escolha = st.radio('Tipo de fonte:', _OPTIONS,
                           index=_IDX.get(source, 0), key='radio_fonte')
        fonte = _SOURCE_MAP[escolha]

        if fonte == 'excel':
            excel_path = st.text_input('📁 Caminho do arquivo Excel:',
                                       value=cfg['excel'].get('path', EXCEL_PATH), key='excel_path')
            excel_sheet = st.text_input('📋 Nome da aba:',
                                        value=cfg['excel'].get('sheet', 'Planilha1'), key='excel_sheet')
            if st.button('💾 Salvar', key='salvar_excel', use_container_width=True):
                cfg['source'] = 'excel'
                cfg['excel'] = {'path': excel_path, 'sheet': excel_sheet}
                save_config(cfg)
                st.cache_data.clear()
                st.rerun()

        elif fonte == 'sqlite':
            default_db = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'banco_comissoes.db')
            sqlite_path = st.text_input('📂 Caminho do banco (.db):',
                                        value=cfg.get('sqlite', {}).get('path', default_db), key='sqlite_path')
            db_existe = os.path.exists(sqlite_path)
            if db_existe:
                st.success(f'✅ Banco encontrado ({os.path.getsize(sqlite_path)//1024} KB)')
            else:
                st.warning('⚠️ Banco não encontrado. Execute: `py excel_para_banco.py`')
            if st.button('💾 Salvar', key='salvar_sqlite', use_container_width=True, disabled=not db_existe):
                cfg['source'] = 'sqlite'
                cfg['sqlite'] = {'path': sqlite_path}
                save_config(cfg)
                st.cache_data.clear()
                st.rerun()

        elif fonte == 'mysql':
            c1, c2 = st.columns([3, 1])
            host = c1.text_input('Host:', value=cfg['mysql'].get('host', 'localhost'), key='mysql_host')
            port = c2.text_input('Porta:', value=str(cfg['mysql'].get('port', 3306)), key='mysql_port')
            database = st.text_input('Banco:', value=cfg['mysql'].get('database', ''), key='mysql_db')
            user = st.text_input('Usuário:', value=cfg['mysql'].get('user', ''), key='mysql_user')
            password = st.text_input('Senha:', value=cfg['mysql'].get('password', ''), type='password', key='mysql_pwd')
            query = st.text_area('Query:', value=cfg['mysql'].get('query', 'SELECT * FROM comissoes'), key='mysql_query', height=60)
            c1b, c2b = st.columns(2)
            if c1b.button('🔌 Testar', key='testar_mysql', use_container_width=True):
                err = test_mysql_connection({'host': host, 'port': port, 'database': database, 'user': user, 'password': password, 'query': query})
                st.error(f'❌ {err}') if err else st.success('✅ Conexão OK!')
            if c2b.button('💾 Salvar', key='salvar_mysql', use_container_width=True):
                cfg['source'] = 'mysql'
                cfg['mysql'] = {'host': host, 'port': int(port or 3306), 'database': database, 'user': user, 'password': password, 'query': query}
                save_config(cfg); st.cache_data.clear(); st.rerun()

        elif fonte == 'postgresql':
            c1, c2 = st.columns([3, 1])
            host = c1.text_input('Host:', value=cfg['postgresql'].get('host', 'localhost'), key='pg_host')
            port = c2.text_input('Porta:', value=str(cfg['postgresql'].get('port', 5432)), key='pg_port')
            database = st.text_input('Banco:', value=cfg['postgresql'].get('database', ''), key='pg_db')
            user = st.text_input('Usuário:', value=cfg['postgresql'].get('user', ''), key='pg_user')
            password = st.text_input('Senha:', value=cfg['postgresql'].get('password', ''), type='password', key='pg_pwd')
            query = st.text_area('Query:', value=cfg['postgresql'].get('query', 'SELECT * FROM comissoes'), key='pg_query', height=60)
            c1b, c2b = st.columns(2)
            if c1b.button('🔌 Testar', key='testar_pg', use_container_width=True):
                err = test_postgresql_connection({'host': host, 'port': port, 'database': database, 'user': user, 'password': password, 'query': query})
                st.error(f'❌ {err}') if err else st.success('✅ Conexão OK!')
            if c2b.button('💾 Salvar', key='salvar_pg', use_container_width=True):
                cfg['source'] = 'postgresql'
                cfg['postgresql'] = {'host': host, 'port': int(port or 5432), 'database': database, 'user': user, 'password': password, 'query': query}
                save_config(cfg); st.cache_data.clear(); st.rerun()

        elif fonte == 'csv':
            csv_path = st.text_input('📁 Caminho do CSV:',
                                     value=cfg['csv'].get('path', './sample_data.csv'), key='csv_path')
            sep = st.text_input('Separador:', value=cfg['csv'].get('separator', ','), key='csv_sep')
            csv_existe = os.path.exists(csv_path)
            if csv_existe:
                st.success(f'✅ Arquivo encontrado')
            else:
                st.warning('⚠️ Arquivo não encontrado.')
            if st.button('💾 Salvar', key='salvar_csv', use_container_width=True, disabled=not csv_existe):
                cfg['source'] = 'csv'
                cfg['csv'] = {'path': csv_path, 'separator': sep}
                save_config(cfg); st.cache_data.clear(); st.rerun()

        elif fonte == 'google_sheets':
            spreadsheet_id = st.text_input('ID da planilha:', value=cfg['google_sheets'].get('spreadsheet_id', ''), key='gs_id')
            sheet_name = st.text_input('Nome da aba:', value=cfg['google_sheets'].get('sheet_name', 'Planilha1'), key='gs_sheet')
            creds_file = st.text_input('Arquivo de credenciais:', value=cfg['google_sheets'].get('credentials_file', 'credentials.json'), key='gs_creds')
            st.caption('Baixe o JSON da Google Cloud Console e coloque na pasta do projeto.')
            if st.button('💾 Salvar', key='salvar_gs', use_container_width=True):
                cfg['source'] = 'google_sheets'
                cfg['google_sheets'] = {'spreadsheet_id': spreadsheet_id, 'sheet_name': sheet_name, 'credentials_file': creds_file}
                save_config(cfg); st.cache_data.clear(); st.rerun()

        elif fonte == 'api_rest':
            url = st.text_input('URL da API:', value=cfg['api_rest'].get('url', ''), key='api_url')
            method = st.selectbox('Método HTTP:', ['GET', 'POST'], key='api_method',
                                  index=0 if cfg['api_rest'].get('method', 'GET') == 'GET' else 1)
            data_path = st.text_input('Caminho para os dados no JSON (ex: data ou data.records):',
                                      value=cfg['api_rest'].get('data_path', 'data'), key='api_path')
            st.caption('Adicione headers de autenticação diretamente no config.json se necessário.')
            if st.button('💾 Salvar', key='salvar_api', use_container_width=True):
                cfg['source'] = 'api_rest'
                cfg['api_rest'] = {'url': url, 'method': method, 'headers': cfg['api_rest'].get('headers', {}), 'data_path': data_path}
                save_config(cfg); st.cache_data.clear(); st.rerun()

        st.divider()
        st.caption(f'**Ativo:** {source}')
```

- [ ] **Step 3: Adicionar `render_schema_settings()` e incluir no `render_sidebar()`**

```python
def render_schema_settings(data: dict):
    """Painel para configurar empresas e período a analisar."""
    cfg = load_config()
    schema = cfg.get('schema', {})
    all_companies = sorted(data['df']['empresa'].unique().tolist()) if not data['df'].empty else schema.get('companies', [])

    with st.expander('🏢 Empresas & Período', expanded=False):
        selected_companies = st.multiselect(
            'Empresas para analisar:',
            options=all_companies,
            default=schema.get('companies', all_companies),
            key='schema_companies',
        )
        if st.button('💾 Salvar empresas', key='salvar_schema', use_container_width=True):
            cfg['schema']['companies'] = selected_companies
            save_config(cfg)
            st.cache_data.clear()
            st.success('✅ Schema salvo! Recarregando...')
            st.rerun()
```

Dentro de `render_sidebar()`, após `render_fonte_dados()`, adicionar:
```python
        render_schema_settings(data)  # data é passado como parâmetro
```

- [ ] **Step 4: Atualizar `main()` — abas dinâmicas por empresa e chart_monthly_comparison**

Substituir o bloco de tabs e a aba de projeção em `main()`:

```python
def main():
    render_sidebar()
    d = st.session_state.dark_mode

    try:
        data = get_data()
    except FileNotFoundError as exc:
        st.error(f'Arquivo não encontrado: {exc}')
        st.info('Verifique a configuração da fonte de dados no painel ⚙️.')
        st.stop()

    companies = data.get('companies', ['JURATOYS', 'MAPED'])
    periods = data.get('periods', MONTHS)

    # Atualizar sidebar com dados disponíveis (para schema_settings)
    with st.sidebar:
        render_schema_settings(data)

    tab_labels = ['📊  Resumo Geral'] + [f'🔵  {c}' for c in companies] + ['📅  Projeção Mensal']
    tabs = st.tabs(tab_labels)

    # ── Resumo Geral ──────────────────────────────────────────────────────────
    with tabs[0]:
        st.markdown('## Resumo Geral — WBL PRIME')
        render_kpi_row(data['kpis'], data['num_clients'])
        st.markdown('---')
        c1, c2 = st.columns([2, 1])
        with c1:
            st.plotly_chart(chart_monthly_totals(data['monthly_totals'], d, periods),
                            use_container_width=True)
        with c2:
            st.plotly_chart(chart_empresa_donut(data['df'], d), use_container_width=True)
        st.plotly_chart(chart_by_rate(data['by_rate'], d), use_container_width=True)

    # ── Aba por empresa (dinâmica) ─────────────────────────────────────────────
    _colors = ['metric-value', 'metric-value-purple']
    _chart_colors = ['#4F8EF7', '#7C3AED', '#10B981', '#F59E0B', '#EF4444']
    for i, company in enumerate(companies):
        with tabs[i + 1]:
            st.markdown(f'## {company}')
            company_df = data['df_by_company'].get(company, pd.DataFrame())
            render_empresa_kpis(company_df, _colors[i % len(_colors)])
            st.markdown('---')
            company_monthly = data['monthly_by_company'].get(company, {})
            color = _chart_colors[i % len(_chart_colors)]
            st.plotly_chart(
                chart_monthly_empresa(company_monthly, company, color, d, periods),
                use_container_width=True,
            )
            c1, c2 = st.columns([1, 1])
            with c1:
                st.plotly_chart(chart_taxa_empresa(company_df, company, d), use_container_width=True)
            with c2:
                st.plotly_chart(chart_top10(company_df, company, d), use_container_width=True)
            st.markdown('#### Clientes')
            render_table(company_df)

    # ── Projeção Mensal ───────────────────────────────────────────────────────
    with tabs[-1]:
        st.markdown('## Projeção Mensal de Comissões')
        st.plotly_chart(
            chart_monthly_comparison(data['monthly_by_company'], d, periods),
            use_container_width=True,
        )

        proj_data = {'Mês': periods}
        for company in companies:
            monthly = data['monthly_by_company'].get(company, {})
            proj_data[f'{company} (R$)'] = [_brl(monthly.get(m, 0)) for m in periods]
        proj_data['Total (R$)'] = [_brl(data['monthly_totals'].get(m, 0)) for m in periods]
        st.dataframe(pd.DataFrame(proj_data), use_container_width=True, hide_index=True)

        st.markdown('---')
        st.markdown('### 📄 Exportar Relatório PDF')
        if st.button('⬇️ Gerar PDF — Projeção Mensal'):
            with st.spinner('Gerando PDF...'):
                pdf_bytes = generate_pdf(
                    kpis=data['kpis'],
                    monthly_totals=data['monthly_totals'],
                    monthly_juratoys=data['monthly_by_company'].get(companies[0], {}),
                    monthly_maped=data['monthly_by_company'].get(companies[1] if len(companies) > 1 else companies[0], {}),
                    logo_path=LOGO_PATH,
                )
            filename = f"projecao_wbl_{datetime.datetime.now().strftime('%Y%m%d')}.pdf"
            st.download_button(
                label='📥 Clique aqui para baixar o PDF',
                data=pdf_bytes,
                file_name=filename,
                mime='application/pdf',
            )
```

- [ ] **Step 5: Rodar todos os testes**

```bash
py -m pytest tests/ -v
```
Esperado: todos passando (dashboard.py não é testado unitariamente — verificação visual na Task 14)

- [ ] **Step 6: Commit**

```bash
git add dashboard.py
git commit -m "feat: dashboard supports 7 connectors and dynamic company tabs"
```

---

## Task 13: Arquivos de portabilidade

**Files:**
- Create: `.env.example`
- Create: `.gitignore`
- Create: `README.md`
- Modify: `requirements.txt`

- [ ] **Step 1: Criar `.env.example`**

```
# MySQL / MariaDB
DB_MYSQL_HOST=localhost
DB_MYSQL_PORT=3306
DB_MYSQL_NAME=
DB_MYSQL_USER=
DB_MYSQL_PASSWORD=

# PostgreSQL
DB_PG_HOST=localhost
DB_PG_PORT=5432
DB_PG_NAME=
DB_PG_USER=
DB_PG_PASSWORD=

# Google Sheets
GOOGLE_SHEETS_CREDENTIALS_FILE=credentials.json
GOOGLE_SHEETS_SPREADSHEET_ID=

# API REST (adicione headers de autenticação diretamente em config.json)
```

- [ ] **Step 2: Criar `.gitignore`**

```
# Banco local
banco_comissoes.db
*.db

# Credenciais e ambiente
.env
credentials.json
*.pem
*.key

# Python
__pycache__/
*.pyc
*.pyo
.pytest_cache/
*.egg-info/

# Arquivos locais
*.xlsx
comissoes_mysql.sql
teste_*.pdf
```

- [ ] **Step 3: Criar `README.md`**

```markdown
# Dashboard de Comissões

Dashboard interativo de análise de comissões em Python/Streamlit, com suporte a 7 fontes de dados.

## Instalação rápida

```bash
git clone <url-do-repo>
cd "Dashboard Comissão"
py -m pip install -r requirements.txt
py -m streamlit run dashboard.py
```

## Fontes de dados suportadas

| Fonte | Dependência extra |
|---|---|
| Excel (.xlsx) | — (já incluído) |
| SQLite | — (já incluído) |
| CSV | — (já incluído) |
| MySQL / MariaDB | `py -m pip install mysql-connector-python` |
| PostgreSQL | `py -m pip install psycopg2-binary` |
| Google Sheets | `py -m pip install gspread google-auth` |
| API REST | `py -m pip install requests` |

## Primeiros passos com seus dados

1. Coloque seu arquivo CSV ou Excel na pasta do projeto
2. Abra o dashboard e clique em **⚙️ Fonte de Dados** na sidebar
3. Selecione o tipo de fonte e configure o caminho
4. Clique em **💾 Salvar** — o dashboard recarrega com seus dados

### Estrutura mínima esperada no CSV / banco de dados

| Coluna | Tipo | Descrição |
|---|---|---|
| `cliente` | texto | Nome do cliente |
| `valor` | número | Valor da venda |
| `empresa` | texto | Nome da empresa (ex: JURATOYS) |
| `comissao_pct` | número | Percentual de comissão (ex: 8 para 8%) |
| `valor_comissao` | número | Valor da comissão |
| `faturado` | número | Valor faturado |
| `saldo` | número | Saldo a receber |
| `total_faturado` | número | Total faturado acumulado |
| `MAIO/25` ... | número | Projeção por mês (uma coluna por mês) |

## Configurar via painel

- **⚙️ Fonte de Dados** — trocar entre 7 fontes sem tocar no código
- **🏢 Empresas & Período** — selecionar quais empresas e meses analisar

## Rodar os testes

```bash
py -m pytest tests/ -v
```

## Dados de demonstração

O arquivo `sample_data.csv` contém dados fictícios para testar o dashboard sem configuração adicional.
```

- [ ] **Step 4: Atualizar `requirements.txt`**

```
# Core (obrigatório)
streamlit>=1.32
pandas>=2.0
openpyxl>=3.1
plotly>=5.0
matplotlib>=3.8
pytest>=9.0

# Conectores opcionais — instale apenas o que precisar:
# MySQL/MariaDB:   py -m pip install mysql-connector-python
# PostgreSQL:      py -m pip install psycopg2-binary
# Google Sheets:   py -m pip install gspread google-auth
# API REST:        py -m pip install requests
```

- [ ] **Step 5: Commit**

```bash
git add .env.example .gitignore README.md requirements.txt
git commit -m "docs: add portability files for GitHub publication"
```

---

## Task 14: Verificação final

**Files:** nenhum

- [ ] **Step 1: Rodar suite completa**

```bash
py -m pytest tests/ -v
```
Esperado: todos os testes passando, 0 falhas.
Registre a contagem exata de testes na saída antes de continuar.

- [ ] **Step 2: Verificar que nenhum caminho absoluto pessoal ficou no repositório**

```bash
grep -r "C:\\\\Users\\\\William" . --include="*.py" --include="*.json" --include="*.md"
```
Esperado: nenhuma linha encontrada (somente banco_comissoes.db no SQLite path do config.json é aceitável se for relativo).

- [ ] **Step 3: Verificar que config.json usa caminhos relativos**

```bash
py -c "import json; c=json.load(open('config.json')); print(c['sqlite']['path']); print(c['excel']['path'])"
```
Esperado: `./banco_comissoes.db` e `./sample_data.xlsx`

- [ ] **Step 4: Subir o Streamlit e confirmar que abre sem erro**

```bash
py -m streamlit run dashboard.py --server.headless true
```
Esperado: `You can now view your Streamlit app in your browser` na saída, sem traceback.

- [ ] **Step 5: Commit final**

```bash
git add -A
git status
git commit -m "chore: final verification — plugin architecture complete"
```

---

## Critérios de aceitação

1. `py -m pytest tests/ -v` → 0 falhas
2. Nenhum caminho absoluto pessoal no repositório
3. `config.json` com caminhos relativos por padrão
4. Dashboard abre com `sample_data.csv` sem configuração extra
5. Trocar `"source"` no `config.json` para qualquer um dos 7 conectores → dashboard carrega sem erro (dado dependências instaladas)
6. `companies` no schema configurável pelo painel ⚙️