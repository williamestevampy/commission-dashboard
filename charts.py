import plotly.graph_objects as go
import pandas as pd
from data_loader import MONTHS

# ── Paleta dark ──────────────────────────────────────────────────────────────
BLUE   = '#4F8EF7'
PURPLE = '#7C3AED'
PEAK   = '#F59E0B'

_DARK  = dict(bg='#1A1F2E', paper='#0D1117', grid='#2D3748', text='#E2E8F0')
_LIGHT = dict(bg='#FFFFFF',  paper='#F8FAFC', grid='#E2E8F0', text='#1E293B')

_EMPRESA_COLORS = {'JURATOYS': BLUE, 'MAPED': PURPLE}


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
    border = BLUE
    return dict(bgcolor=bg, bordercolor=border, font=dict(color=t['text'], size=12))


# ── Formatação brasileira ─────────────────────────────────────────────────────
def _brl(v: float) -> str:
    return f'R$ {v:,.2f}'.replace(',', 'X').replace('.', ',').replace('X', '.')


def _brl_k(v: float) -> str:
    return f'R$ {v:,.0f}'.replace(',', 'X').replace('.', ',').replace('X', '.')


def _peak_colors(values: list, base: str) -> list:
    max_val = max(values) if values else 0
    if max_val == 0:
        return [base] * len(values)
    return [PEAK if v == max_val else base for v in values]


# ── Gráficos ──────────────────────────────────────────────────────────────────

def chart_monthly_totals(monthly_totals: dict, dark: bool = True) -> go.Figure:
    values = [monthly_totals.get(m, 0) for m in MONTHS]
    fig = go.Figure(go.Bar(
        x=MONTHS, y=values,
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
    custom = [_brl(v) for v in by_emp['valor']]
    fig = go.Figure(go.Pie(
        labels=by_emp['empresa'], values=by_emp['valor'],
        hole=0.55,
        marker=dict(colors=[BLUE, PURPLE]),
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
    rates   = sorted(by_rate.keys())
    labels  = [f'{r}%' for r in rates]
    valores  = [by_rate[r]['valor']    for r in rates]
    comissoes = [by_rate[r]['comissao'] for r in rates]

    # customdata com label e valor formatado por barra
    cdata_v = [[lbl, _brl(v)] for lbl, v in zip(labels, valores)]
    cdata_c = [[lbl, _brl(c)] for lbl, c in zip(labels, comissoes)]

    fig = go.Figure([
        go.Bar(
            name='Valor Vendido', x=labels, y=valores, marker_color=BLUE,
            customdata=cdata_v,
            hovertemplate='<b>Comissão %{customdata[0]}</b><br>Valor Vendido: %{customdata[1]}<extra></extra>',
            hoverlabel=_hoverstyle(dark),
        ),
        go.Bar(
            name='Valor Comissão', x=labels, y=comissoes, marker_color=PURPLE,
            customdata=cdata_c,
            hovertemplate='<b>Comissão %{customdata[0]}</b><br>Valor Comissão: %{customdata[1]}<extra></extra>',
            hoverlabel=_hoverstyle(dark),
        ),
    ])
    fig.update_layout(**_layout(dark), barmode='group',
                      title=dict(text='Vendas e Comissão por % de Comissão',
                                 font=dict(color=_theme(dark)['text'], size=14)),
                      legend=dict(font=dict(color=_theme(dark)['text'])))
    return fig


def chart_monthly_empresa(monthly: dict, title: str, color: str, dark: bool = True) -> go.Figure:
    values = [monthly.get(m, 0) for m in MONTHS]
    fig = go.Figure(go.Bar(
        x=MONTHS, y=values,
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
    color   = _EMPRESA_COLORS.get(empresa, BLUE)
    valores = top['valor'].tolist()
    max_val = max(valores) if valores else 1
    t = _theme(dark)

    fig = go.Figure(go.Bar(
        x=valores, y=top['cliente'],
        orientation='h',
        marker_color=color,
        # Labels dentro das barras — sempre visíveis independente do tamanho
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
    ly['yaxis'] = dict(autorange='reversed', gridcolor=t['grid'],
                       tickfont=dict(color=t['text'], size=9))
    # Espaço extra à direita para labels que transbordam (barras muito curtas)
    ly['xaxis'] = dict(gridcolor=t['grid'], tickfont=dict(color=t['text']),
                       range=[0, max_val * 1.3])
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


def chart_monthly_comparison(monthly_juratoys: dict, monthly_maped: dict, dark: bool = True) -> go.Figure:
    j_vals = [monthly_juratoys.get(m, 0) for m in MONTHS]
    m_vals = [monthly_maped.get(m, 0)    for m in MONTHS]
    t = _theme(dark)
    fig = go.Figure([
        go.Scatter(
            x=MONTHS, y=j_vals, mode='lines+markers', name='JURATOYS',
            line=dict(color=BLUE, width=2), marker=dict(size=6),
            customdata=[_brl(v) for v in j_vals],
            hovertemplate='<b>%{x}</b><br>JURATOYS: %{customdata}<extra></extra>',
            hoverlabel=_hoverstyle(dark),
        ),
        go.Scatter(
            x=MONTHS, y=m_vals, mode='lines+markers', name='MAPED',
            line=dict(color=PURPLE, width=2), marker=dict(size=6),
            customdata=[_brl(v) for v in m_vals],
            hovertemplate='<b>%{x}</b><br>MAPED: %{customdata}<extra></extra>',
            hoverlabel=_hoverstyle(dark),
        ),
    ])
    ly = {**_layout(dark)}
    ly['xaxis'] = dict(tickangle=-45, gridcolor=t['grid'], tickfont=dict(color=t['text']))
    fig.update_layout(**ly,
                      title=dict(text='Projeção Mensal — JURATOYS vs MAPED',
                                 font=dict(color=t['text'], size=14)),
                      legend=dict(font=dict(color=t['text'])))
    return fig
