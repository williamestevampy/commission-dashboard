import plotly.graph_objects as go
import pandas as pd
from data_loader import MONTHS

BLUE = '#4F8EF7'
PURPLE = '#7C3AED'
PEAK = '#F59E0B'
BG = '#1A1F2E'
GRID = '#2D3748'
TEXT = '#E2E8F0'

_EMPRESA_COLORS = {'JURATOYS': BLUE, 'MAPED': PURPLE}

_LAYOUT = dict(
    paper_bgcolor=BG,
    plot_bgcolor=BG,
    font=dict(color=TEXT, family='Arial'),
    margin=dict(l=40, r=20, t=50, b=70),
    xaxis=dict(gridcolor=GRID, tickfont=dict(color=TEXT)),
    yaxis=dict(gridcolor=GRID, tickfont=dict(color=TEXT)),
)


def _peak_colors(values: list, base: str) -> list:
    max_val = max(values) if values else 0
    if max_val == 0:
        return [base] * len(values)
    return [PEAK if v == max_val else base for v in values]


def chart_monthly_totals(monthly_totals: dict) -> go.Figure:
    values = [monthly_totals.get(m, 0) for m in MONTHS]
    fig = go.Figure(go.Bar(
        x=MONTHS, y=values,
        marker_color=_peak_colors(values, BLUE),
        text=[f'R$ {v:,.0f}' if v > 0 else '' for v in values],
        textposition='outside',
        textfont=dict(color=TEXT, size=9),
    ))
    fig.update_layout(**_LAYOUT,
                      title=dict(text='Comissões por Mês — Total', font=dict(color=TEXT, size=14)))
    fig.update_xaxes(tickangle=-45)
    return fig


def chart_empresa_donut(df: pd.DataFrame) -> go.Figure:
    by_emp = df.groupby('empresa')['valor'].sum().reset_index()
    fig = go.Figure(go.Pie(
        labels=by_emp['empresa'],
        values=by_emp['valor'],
        hole=0.55,
        marker=dict(colors=[BLUE, PURPLE]),
        textfont=dict(color=TEXT),
    ))
    fig.update_layout(**_LAYOUT,
                      title=dict(text='Vendas por Empresa', font=dict(color=TEXT, size=14)))
    return fig


def chart_by_rate(by_rate: dict) -> go.Figure:
    rates = sorted(by_rate.keys())
    labels = [f'{r}%' for r in rates]
    fig = go.Figure([
        go.Bar(name='Valor Vendido', x=labels,
               y=[by_rate[r]['valor'] for r in rates], marker_color=BLUE),
        go.Bar(name='Valor Comissão', x=labels,
               y=[by_rate[r]['comissao'] for r in rates], marker_color=PURPLE),
    ])
    fig.update_layout(**_LAYOUT, barmode='group',
                      title=dict(text='Vendas e Comissão por Taxa (%)', font=dict(color=TEXT, size=14)),
                      legend=dict(font=dict(color=TEXT)))
    return fig


def chart_monthly_empresa(monthly: dict, title: str, color: str) -> go.Figure:
    values = [monthly.get(m, 0) for m in MONTHS]
    fig = go.Figure(go.Bar(
        x=MONTHS, y=values,
        marker_color=_peak_colors(values, color),
        text=[f'R$ {v:,.0f}' if v > 0 else '' for v in values],
        textposition='outside',
        textfont=dict(color=TEXT, size=9),
    ))
    fig.update_layout(**_LAYOUT,
                      title=dict(text=f'Comissões por Mês — {title}', font=dict(color=TEXT, size=14)))
    fig.update_xaxes(tickangle=-45)
    return fig


def chart_top10(df: pd.DataFrame, empresa: str) -> go.Figure:
    top = df.nlargest(10, 'valor')[['cliente', 'valor']].copy()
    top['cliente'] = top['cliente'].str[:35]
    color = _EMPRESA_COLORS.get(empresa, BLUE)
    fig = go.Figure(go.Bar(
        x=top['valor'], y=top['cliente'],
        orientation='h',
        marker_color=color,
        text=[f'R$ {v:,.0f}' for v in top['valor']],
        textposition='outside',
        textfont=dict(color=TEXT, size=9),
    ))
    layout = {**_LAYOUT}
    layout['yaxis'] = dict(autorange='reversed', gridcolor=GRID, tickfont=dict(color=TEXT, size=9))
    fig.update_layout(**layout,
                      title=dict(text=f'Top 10 Clientes — {empresa}', font=dict(color=TEXT, size=14)),
                      height=380)
    return fig


def chart_maped_by_rate(df_maped: pd.DataFrame) -> go.Figure:
    return chart_taxa_empresa(df_maped, 'MAPED')


def chart_taxa_empresa(df: pd.DataFrame, empresa: str) -> go.Figure:
    by_rate = df.groupby('comissao_pct')['valor'].sum().reset_index()
    by_rate['label'] = by_rate['comissao_pct'].astype(str) + '%'
    fig = go.Figure(go.Pie(
        labels=by_rate['label'],
        values=by_rate['valor'],
        hole=0.4,
        marker=dict(colors=[BLUE, PURPLE, '#10B981', '#F59E0B', '#EF4444']),
        textfont=dict(color=TEXT),
    ))
    fig.update_layout(**_LAYOUT,
                      title=dict(text=f'{empresa} — Distribuição por Taxa de Comissão',
                                 font=dict(color=TEXT, size=14)))
    return fig


def chart_monthly_comparison(monthly_juratoys: dict, monthly_maped: dict) -> go.Figure:
    fig = go.Figure([
        go.Scatter(
            x=MONTHS, y=[monthly_juratoys.get(m, 0) for m in MONTHS],
            mode='lines+markers', name='JURATOYS',
            line=dict(color=BLUE, width=2), marker=dict(size=6),
        ),
        go.Scatter(
            x=MONTHS, y=[monthly_maped.get(m, 0) for m in MONTHS],
            mode='lines+markers', name='MAPED',
            line=dict(color=PURPLE, width=2), marker=dict(size=6),
        ),
    ])
    layout = {**_LAYOUT}
    layout['xaxis'] = dict(tickangle=-45, gridcolor=GRID, tickfont=dict(color=TEXT))
    fig.update_layout(**layout,
                      title=dict(text='Projeção Mensal — JURATOYS vs MAPED', font=dict(color=TEXT, size=14)),
                      legend=dict(font=dict(color=TEXT)))
    return fig
