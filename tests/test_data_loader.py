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