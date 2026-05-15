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