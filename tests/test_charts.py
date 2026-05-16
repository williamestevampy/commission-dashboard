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
