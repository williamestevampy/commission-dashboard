# data_loader.py
import json
import logging
import os
from collections import defaultdict

import pandas as pd

from connectors import CONNECTOR_MAP

logger = logging.getLogger(__name__)

# ── Constantes de backward-compat ─────────────────────────────────────────────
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

    if kpis is None:
        kpis = {
            'total_vendido': float(df[value_col].sum()) if value_col in df.columns else 0.0,
            'total_faturado': float(df['total_faturado'].sum()) if 'total_faturado' in df.columns else 0.0,
            'saldo_receber': float(df['saldo'].sum()) if 'saldo' in df.columns else 0.0,
            'total_comissao': float(df[commission_val_col].sum()) if commission_val_col in df.columns else 0.0,
        }

    if monthly_totals is None:
        monthly_totals = {
            p: float(df[p].sum()) if p in df.columns else 0.0
            for p in periods
        }

    df_by_company = {}
    monthly_by_company = {}
    for company in companies:
        cdf = (
            df[df[company_col] == company].reset_index(drop=True)
            if not df.empty and company_col in df.columns
            else pd.DataFrame(columns=_empty_cols)
        )
        df_by_company[company] = cdf
        monthly_by_company[company] = {
            p: float(cdf[p].sum()) if p in cdf.columns else 0.0
            for p in periods
        }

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

    # Backward-compat aliases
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