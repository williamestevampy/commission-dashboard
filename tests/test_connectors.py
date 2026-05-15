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