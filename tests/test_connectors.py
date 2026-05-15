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


import os as _os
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


import os as _os2
from connectors.csv_connector import CSVConnector

_CSV_PATH = _os2.path.join(_os2.path.dirname(_os2.path.dirname(__file__)), 'sample_data.csv')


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