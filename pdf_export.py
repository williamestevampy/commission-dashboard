import io
import os
import tempfile
import threading
from datetime import datetime

import plotly.io as pio
from fpdf import FPDF

from charts import chart_monthly_comparison
from data_loader import MONTHS

_KALEIDO_TIMEOUT = 20  # seconds; kaleido 0.2.x can hang on Windows


def _to_image_with_timeout(fig, **kwargs) -> bytes:
    """Render a Plotly figure to PNG bytes with a hard timeout."""
    result = [None]
    exc = [None]

    def _render():
        try:
            result[0] = pio.to_image(fig, **kwargs)
        except Exception as e:
            exc[0] = e

    t = threading.Thread(target=_render, daemon=True)
    t.start()
    t.join(timeout=_KALEIDO_TIMEOUT)
    if t.is_alive():
        raise RuntimeError('kaleido timed out')
    if exc[0]:
        raise exc[0]
    return result[0]

_NAVY = (27, 58, 107)
_WHITE = (255, 255, 255)
_LGRAY = (240, 242, 245)
_DGRAY = (60, 60, 80)


def _fmt(v: float) -> str:
    return f'R$ {v:,.2f}'.replace(',', 'X').replace('.', ',').replace('X', '.')


class _PDF(FPDF):
    def __init__(self, logo_path: str):
        super().__init__()
        self._logo = logo_path
        self.set_auto_page_break(auto=True, margin=20)

    def header(self):
        if os.path.exists(self._logo):
            self.image(self._logo, x=10, y=8, w=45)
        self.set_font('Helvetica', 'B', 15)
        self.set_text_color(*_NAVY)
        self.set_xy(62, 12)
        self.cell(0, 8, 'Projecao de Comissoes - WBL PRIME')
        self.set_font('Helvetica', '', 8)
        self.set_text_color(*_DGRAY)
        self.set_xy(62, 21)
        self.cell(0, 6, f'Gerado em: {datetime.now().strftime("%d/%m/%Y %H:%M")}')
        self.set_draw_color(*_NAVY)
        self.set_line_width(0.5)
        self.line(10, 30, 200, 30)
        self.ln(24)

    def footer(self):
        self.set_y(-14)
        self.set_font('Helvetica', 'I', 8)
        self.set_text_color(*_DGRAY)
        self.cell(0, 10, f'Pagina {self.page_no()}', align='C')


def generate_pdf(
    kpis: dict,
    monthly_totals: dict,
    monthly_juratoys: dict,
    monthly_maped: dict,
    logo_path: str = 'logo_wbl.png',
) -> bytes:
    pdf = _PDF(logo_path=logo_path)
    pdf.add_page()

    # Executive summary
    pdf.set_font('Helvetica', 'B', 12)
    pdf.set_text_color(*_NAVY)
    pdf.cell(0, 8, 'Resumo Executivo', ln=True)
    pdf.ln(2)
    for label, value in [
        ('Total Vendido', kpis['total_vendido']),
        ('Total Comissao', kpis['total_comissao']),
        ('Total Faturado', kpis['total_faturado']),
        ('Saldo a Receber', kpis['saldo_receber']),
    ]:
        pdf.set_fill_color(*_LGRAY)
        pdf.set_text_color(*_DGRAY)
        pdf.set_font('Helvetica', '', 10)
        pdf.cell(80, 8, label, border=0, fill=True)
        pdf.set_font('Helvetica', 'B', 10)
        pdf.cell(60, 8, _fmt(value), border=0, fill=True, ln=True)
    pdf.ln(6)

    # Monthly projection table
    pdf.set_font('Helvetica', 'B', 12)
    pdf.set_text_color(*_NAVY)
    pdf.cell(0, 8, 'Projecao Mensal de Comissoes', ln=True)
    pdf.ln(2)

    col_w = [50, 45, 45, 45]
    pdf.set_font('Helvetica', 'B', 9)
    pdf.set_fill_color(*_NAVY)
    pdf.set_text_color(*_WHITE)
    for h, w in zip(['Mes', 'JURATOYS', 'MAPED', 'Total'], col_w):
        pdf.cell(w, 8, h, border=1, fill=True, align='C')
    pdf.ln()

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
        pdf.set_font('Helvetica', '', 9)
        pdf.cell(col_w[0], 7, month, border=1, fill=True)
        pdf.cell(col_w[1], 7, _fmt(j), border=1, fill=True, align='R')
        pdf.cell(col_w[2], 7, _fmt(m), border=1, fill=True, align='R')
        pdf.cell(col_w[3], 7, _fmt(t), border=1, fill=True, align='R')
        pdf.ln()
        fill = not fill

    pdf.set_font('Helvetica', 'B', 9)
    pdf.set_fill_color(*_NAVY)
    pdf.set_text_color(*_WHITE)
    pdf.cell(col_w[0], 8, 'TOTAL', border=1, fill=True)
    for val, w in zip(totals, col_w[1:]):
        pdf.cell(w, 8, _fmt(val), border=1, fill=True, align='R')
    pdf.ln(10)

    # Chart image (kaleido required)
    try:
        fig = chart_monthly_comparison(monthly_juratoys, monthly_maped)
        fig.update_layout(
            width=750, height=320,
            paper_bgcolor='white', plot_bgcolor='white',
            font=dict(color='#1B3A6B'),
            xaxis=dict(gridcolor='#E2E8F0', tickfont=dict(color='#1B3A6B')),
            yaxis=dict(gridcolor='#E2E8F0', tickfont=dict(color='#1B3A6B')),
            legend=dict(font=dict(color='#1B3A6B')),
        )
        img_bytes = _to_image_with_timeout(fig, format='png', width=750, height=320, scale=2)
        with tempfile.NamedTemporaryFile(suffix='.png', delete=False) as tmp:
            tmp.write(img_bytes)
            tmp_path = tmp.name
        try:
            if pdf.get_y() > 210:
                pdf.add_page()
            pdf.set_font('Helvetica', 'B', 12)
            pdf.set_text_color(*_NAVY)
            pdf.cell(0, 8, 'Grafico - Projecao por Empresa', ln=True)
            pdf.ln(2)
            pdf.image(tmp_path, x=10, w=185)
        finally:
            if os.path.exists(tmp_path):
                os.unlink(tmp_path)
    except Exception:
        pdf.set_font('Helvetica', 'I', 9)
        pdf.set_text_color(*_DGRAY)
        pdf.cell(0, 8, '(grafico indisponivel - instale kaleido para exportar graficos)', ln=True)

    return bytes(pdf.output())
