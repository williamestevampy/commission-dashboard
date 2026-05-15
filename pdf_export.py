import io
import os
import tempfile
from datetime import datetime

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
from fpdf import FPDF

from data_loader import MONTHS

_NAVY = (27, 58, 107)
_WHITE = (255, 255, 255)
_LGRAY = (240, 242, 245)
_DGRAY = (60, 60, 80)

_BLUE = '#4F8EF7'
_PURPLE = '#7C3AED'

# Fontes Arial do Windows — suportam acentuação portuguesa
_FONT_REGULAR = r'C:\Windows\Fonts\arial.ttf'
_FONT_BOLD = r'C:\Windows\Fonts\arialbd.ttf'
_FONT_ITALIC = r'C:\Windows\Fonts\ariali.ttf'


def _fmt(v: float) -> str:
    return f'R$ {v:,.2f}'.replace(',', 'X').replace('.', ',').replace('X', '.')


def _chart_png(monthly_juratoys: dict, monthly_maped: dict) -> bytes:
    """Gráfico de barras comparativo com matplotlib."""
    fig, ax = plt.subplots(figsize=(11, 3.8))

    x = list(range(len(MONTHS)))
    width = 0.38

    j_vals = [monthly_juratoys.get(m, 0) for m in MONTHS]
    m_vals = [monthly_maped.get(m, 0) for m in MONTHS]

    ax.bar([i - width / 2 for i in x], j_vals, width, label='JURATOYS', color=_BLUE, alpha=0.9)
    ax.bar([i + width / 2 for i in x], m_vals, width, label='MAPED', color=_PURPLE, alpha=0.9)

    ax.set_xticks(x)
    ax.set_xticklabels(MONTHS, rotation=45, ha='right', fontsize=7)
    ax.set_ylabel('Comissão (R$)', fontsize=8)
    ax.set_title('Projeção Mensal de Comissões — JURATOYS vs MAPED',
                 fontsize=10, color='#1B3A6B', fontweight='bold', pad=10)
    ax.legend(fontsize=8, loc='upper left')
    ax.yaxis.set_major_formatter(mtick.FuncFormatter(
        lambda v, _: f'R$ {v:,.0f}'.replace(',', 'X').replace('.', ',').replace('X', '.')
    ))
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.tick_params(labelsize=7)
    ax.set_facecolor('#F8F9FA')
    fig.patch.set_facecolor('white')

    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format='png', dpi=150, bbox_inches='tight', facecolor='white')
    plt.close(fig)
    buf.seek(0)
    return buf.read()


class _PDF(FPDF):
    def __init__(self, logo_path: str):
        super().__init__()
        self._logo = logo_path
        self.set_auto_page_break(auto=True, margin=20)

        # Carrega Arial com suporte a Unicode (acentuação portuguesa)
        if os.path.exists(_FONT_REGULAR):
            self.add_font('Arial', '', _FONT_REGULAR)
            self.add_font('Arial', 'B', _FONT_BOLD)
            self.add_font('Arial', 'I', _FONT_ITALIC)
            self._f = 'Arial'
        else:
            self._f = 'Helvetica'  # fallback sem acentos

    def _set(self, style: str = '', size: int = 10):
        self.set_font(self._f, style, size)

    def header(self):
        # Logo quadrado 1024x1024px — w=30mm → height=30mm, ends at y=35
        _LOGO_W = 30
        if os.path.exists(self._logo):
            self.image(self._logo, x=10, y=5, w=_LOGO_W)

        # Título à direita do logo
        self._set('B', 14)
        self.set_text_color(*_NAVY)
        self.set_xy(44, 11)
        self.cell(159, 8, 'Projeção de Comissões — WBL PRIME', align='C')

        # Data de geração
        self._set('', 8)
        self.set_text_color(*_DGRAY)
        self.set_xy(44, 22)
        self.cell(159, 5, f'Gerado em: {datetime.now().strftime("%d/%m/%Y  %H:%M")}', align='C')

        # Linha separadora ABAIXO do logo (logo termina em y=35, linha em y=38)
        self.set_draw_color(*_NAVY)
        self.set_line_width(0.6)
        self.line(10, 38, 200, 38)

        # Cursor abaixo do cabeçalho
        self.set_y(42)

    def footer(self):
        self.set_y(-14)
        self._set('I', 8)
        self.set_text_color(*_DGRAY)
        self.cell(0, 10, f'Página {self.page_no()}', align='C')


def _draw_resumo(pdf: _PDF, kpis: dict) -> None:
    pdf._set('B', 12)
    pdf.set_text_color(*_NAVY)
    pdf.cell(0, 8, 'Resumo Executivo', new_x='LMARGIN', new_y='NEXT')
    pdf.ln(2)

    for label, value in [
        ('Total Vendido', kpis['total_vendido']),
        ('Total Comissão', kpis['total_comissao']),
        ('Total Faturado', kpis['total_faturado']),
        ('Saldo a Receber', kpis['saldo_receber']),
    ]:
        pdf.set_fill_color(*_LGRAY)
        pdf.set_text_color(*_DGRAY)
        pdf._set('', 10)
        pdf.cell(85, 9, label, border=0, fill=True)
        pdf._set('B', 10)
        pdf.set_text_color(*_NAVY)
        pdf.cell(65, 9, _fmt(value), border=0, fill=True, new_x='LMARGIN', new_y='NEXT')
    pdf.ln(6)


def _draw_tabela(pdf: _PDF, monthly_juratoys: dict, monthly_maped: dict, monthly_totals: dict) -> None:
    pdf._set('B', 12)
    pdf.set_text_color(*_NAVY)
    pdf.cell(0, 8, 'Projeção Mensal de Comissões', new_x='LMARGIN', new_y='NEXT')
    pdf.ln(2)

    col_w = [48, 46, 46, 46]

    # Cabeçalho da tabela
    pdf._set('B', 9)
    pdf.set_fill_color(*_NAVY)
    pdf.set_text_color(*_WHITE)
    for h, w in zip(['Mês', 'JURATOYS', 'MAPED', 'Total'], col_w):
        pdf.cell(w, 9, h, border=1, fill=True, align='C')
    pdf.ln()

    # Linhas de dados
    fill = False
    totals = [0.0, 0.0, 0.0]
    for month in MONTHS:
        j = monthly_juratoys.get(month, 0.0)
        m = monthly_maped.get(month, 0.0)
        t = monthly_totals.get(month, 0.0)
        totals[0] += j
        totals[1] += m
        totals[2] += t

        pdf.set_fill_color(*(_LGRAY if fill else _WHITE))
        pdf.set_text_color(*_DGRAY)
        pdf._set('', 9)
        pdf.cell(col_w[0], 7, month, border=1, fill=True)
        pdf.cell(col_w[1], 7, _fmt(j), border=1, fill=True, align='R')
        pdf.cell(col_w[2], 7, _fmt(m), border=1, fill=True, align='R')
        pdf.cell(col_w[3], 7, _fmt(t), border=1, fill=True, align='R')
        pdf.ln()
        fill = not fill

    # Linha de total
    pdf._set('B', 9)
    pdf.set_fill_color(*_NAVY)
    pdf.set_text_color(*_WHITE)
    pdf.cell(col_w[0], 9, 'TOTAL', border=1, fill=True)
    for val, w in zip(totals, col_w[1:]):
        pdf.cell(w, 9, _fmt(val), border=1, fill=True, align='R')
    pdf.ln(10)


def _draw_grafico(pdf: _PDF, monthly_juratoys: dict, monthly_maped: dict) -> None:
    if pdf.get_y() > 200:
        pdf.add_page()

    pdf._set('B', 12)
    pdf.set_text_color(*_NAVY)
    pdf.cell(0, 8, 'Gráfico — Projeção por Empresa', new_x='LMARGIN', new_y='NEXT')
    pdf.ln(3)

    img_bytes = _chart_png(monthly_juratoys, monthly_maped)
    with tempfile.NamedTemporaryFile(suffix='.png', delete=False) as tmp:
        tmp.write(img_bytes)
        tmp_path = tmp.name
    try:
        pdf.image(tmp_path, x=10, w=188)
    finally:
        if os.path.exists(tmp_path):
            os.unlink(tmp_path)


def generate_pdf(
    kpis: dict,
    monthly_totals: dict,
    monthly_juratoys: dict,
    monthly_maped: dict,
    logo_path: str = 'logo_wbl.png',
) -> bytes:
    pdf = _PDF(logo_path=logo_path)
    pdf.add_page()

    _draw_resumo(pdf, kpis)
    _draw_tabela(pdf, monthly_juratoys, monthly_maped, monthly_totals)
    _draw_grafico(pdf, monthly_juratoys, monthly_maped)

    return bytes(pdf.output())
