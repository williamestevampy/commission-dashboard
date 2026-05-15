# Dashboard Comissões WBL PRIME — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a local Streamlit dashboard that reads the WBL PRIME commission Excel file, displays KPIs and Plotly charts across 4 tabs with dark navy theme and logo, and exports monthly projections as downloadable PDF.

**Architecture:** Modular single-process Streamlit app. `data_loader.py` reads Excel with 30s cache and returns structured dicts/DataFrames. `charts.py` contains pure functions returning Plotly figures. `pdf_export.py` generates PDF bytes via fpdf2 with embedded chart image. `logo_utils.py` removes white background with Pillow. `dashboard.py` wires everything together.

**Tech Stack:** Python 3.14, Streamlit ≥1.35, openpyxl ≥3.1, pandas ≥2.0, Plotly ≥5.20, fpdf2 ≥2.7, kaleido 0.2.1, Pillow ≥10.0, numpy ≥1.26, pytest ≥8.0

---

## File Structure

```
Dashboard Comissão/
├── dashboard.py          # Main app: CSS, sidebar, 4 tabs
├── data_loader.py        # Excel reading + DataFrames (no Streamlit decorators)
├── charts.py             # Plotly figure factory functions (pure, testable)
├── pdf_export.py         # fpdf2 PDF: logo + KPI summary + table + chart image
├── logo_utils.py         # Pillow: remove white background → transparent PNG bytes
├── logo_wbl.png          # Original logo (already copied to project root)
├── requirements.txt
├── instalar.bat
├── iniciar.bat
└── tests/
    ├── conftest.py       # Fixtures: sample Excel, sample data dicts
    ├── test_data_loader.py
    ├── test_charts.py
    └── test_pdf_export.py
```

---

### Task 1: Project Setup — dependencies, scripts, test fixtures

**Files:**
- Create: `requirements.txt`
- Create: `instalar.bat`
- Create: `iniciar.bat`
- Create: `tests/conftest.py`

- [ ] **Step 1: Create requirements.txt**

```
streamlit>=1.35
openpyxl>=3.1
pandas>=2.0
numpy>=1.26
plotly>=5.20
fpdf2>=2.7
kaleido==0.2.1
Pillow>=10.0
pytest>=8.0
```

- [ ] **Step 2: Create instalar.bat**

```bat
@echo off
py -m pip install -r requirements.txt
echo.
echo Instalacao concluida! Feche esta janela e execute iniciar.bat
pause
```

- [ ] **Step 3: Create iniciar.bat**

```bat
@echo off
py -m streamlit run dashboard.py
pause
```

- [ ] **Step 4: Install dependencies**

Run in the project folder (`C:\Users\William Estevam\Desktop\Codigos\ClaudeCode_Projetos\Dashboard Comissão`):
```
py -m pip install -r requirements.txt
```
Expected: all packages install with no errors.

- [ ] **Step 5: Create tests/conftest.py**

```python
import pytest
import openpyxl
from datetime import datetime

MONTHS = [
    'MAIO/25', 'JUNHO/25', 'JULHO/25', 'AGOSTO/25', 'SETEMBRO/25',
    'OUTUBRO/25', 'NOVEMBRO/25', 'DEZEMBRO/25', 'JAN/26', 'FEV/26',
    'MARÇO/26', 'ABRIL/26', 'MAIO/26', 'JUNHO/26',
]

HEADER = [
    'CLIENTE', 'DATA PEDIDO', 'VALOR', 'FATURADO', 'SALDO', 'DATA DO SALDO',
    'TOTAL FATURADO', 'COMISSÃO %', 'VALOR COMISSÃO', 'EMPRESA', 'FATURADO?',
    'FATURAMENTO', 'PARCELAS',
] + MONTHS


@pytest.fixture
def sample_excel(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Planilha1'
    ws.append(HEADER)

    # JURATOYS 8% — installments JUNHO+JULHO
    row_j = ['CLIENTE A', datetime(2025, 4, 1), 10000.0, None, None, None,
              0, 0.08, 800.0, 'JURATOYS', 'SIM', datetime(2025, 4, 10), 2]
    row_j += [None, 400.0, 400.0] + [None] * 11
    ws.append(row_j)

    # MAPED 7% — installment MAIO
    row_m7 = ['CLIENTE B', datetime(2025, 4, 2), 5000.0, 5000.0, 0.0, None,
               5000.0, 0.07, 350.0, 'MAPED', 'SIM', datetime(2025, 4, 15), 1]
    row_m7 += [350.0] + [None] * 13
    ws.append(row_m7)

    # MAPED 4% — installment MAIO
    row_m4 = ['CLIENTE C', datetime(2025, 4, 3), 2000.0, 2000.0, 0.0, None,
               2000.0, 0.04, 80.0, 'MAPED', 'SIM', datetime(2025, 4, 20), 1]
    row_m4 += [80.0] + [None] * 13
    ws.append(row_m4)

    # TOTAL row
    total = ['TOTAL', None, 17000.0, 7000.0, 0.0, None, 7000.0, None, 1230.0,
             None, None, None, 'TOTAL BRUTO']
    total += [430.0, 400.0, 400.0] + [None] * 11
    ws.append(total)

    path = str(tmp_path / 'test.xlsx')
    wb.save(path)
    return path


@pytest.fixture
def sample_kpis():
    return {
        'total_vendido': 17000.0,
        'total_faturado': 7000.0,
        'saldo_receber': 0.0,
        'total_comissao': 1230.0,
    }


@pytest.fixture
def sample_monthly():
    base = {m: 0.0 for m in MONTHS}
    base['MAIO/25'] = 430.0
    base['JUNHO/25'] = 400.0
    base['JULHO/25'] = 400.0
    return base


@pytest.fixture
def sample_monthly_juratoys():
    base = {m: 0.0 for m in MONTHS}
    base['JUNHO/25'] = 400.0
    base['JULHO/25'] = 400.0
    return base


@pytest.fixture
def sample_monthly_maped():
    base = {m: 0.0 for m in MONTHS}
    base['MAIO/25'] = 430.0
    return base


@pytest.fixture
def sample_by_rate():
    return {
        4: {'count': 1, 'valor': 2000.0, 'comissao': 80.0},
        7: {'count': 1, 'valor': 5000.0, 'comissao': 350.0},
        8: {'count': 1, 'valor': 10000.0, 'comissao': 800.0},
    }
```

- [ ] **Step 6: Verify fixture discovery**

```
py -m pytest tests/ --collect-only
```
Expected: fixtures collected, 0 errors.

- [ ] **Step 7: Commit**

```
git init
git add requirements.txt instalar.bat iniciar.bat tests/conftest.py
git commit -m "chore: project setup — requirements, bat scripts, test fixtures"
```

---

### Task 2: Data Loader

**Files:**
- Create: `data_loader.py`
- Create: `tests/test_data_loader.py`

- [ ] **Step 1: Write failing tests — create tests/test_data_loader.py**

```python
import pytest
from data_loader import load_data, MONTHS, COMPANIES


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
```

- [ ] **Step 2: Run — expect FAIL**

```
py -m pytest tests/test_data_loader.py -v
```
Expected: `ModuleNotFoundError: No module named 'data_loader'`

- [ ] **Step 3: Create data_loader.py**

```python
import openpyxl
import pandas as pd
from collections import defaultdict

EXCEL_PATH = r'D:\Downloads\CONTROLE DE COMISSÃO.xlsx atual.xlsx'
SHEET_NAME = 'Planilha1'
COMPANIES = ('JURATOYS', 'MAPED')

MONTHS = [
    'MAIO/25', 'JUNHO/25', 'JULHO/25', 'AGOSTO/25', 'SETEMBRO/25',
    'OUTUBRO/25', 'NOVEMBRO/25', 'DEZEMBRO/25', 'JAN/26', 'FEV/26',
    'MARÇO/26', 'ABRIL/26', 'MAIO/26', 'JUNHO/26',
]
MONTH_COL_START = 13


def load_data(path: str = EXCEL_PATH) -> dict:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[SHEET_NAME]
    all_rows = [r for r in ws.iter_rows(values_only=True) if any(v is not None for v in r)]
    wb.close()

    data_rows = all_rows[1:]  # skip header

    total_row = next((r for r in data_rows if r[0] == 'TOTAL'), None)

    kpis = {
        'total_vendido': float(total_row[2] or 0) if total_row else 0.0,
        'total_faturado': float(total_row[6] or 0) if total_row else 0.0,
        'saldo_receber': float(total_row[4] or 0) if total_row else 0.0,
        'total_comissao': float(total_row[8] or 0) if total_row else 0.0,
    }

    monthly_totals = {
        MONTHS[i]: float(total_row[MONTH_COL_START + i] or 0) if total_row else 0.0
        for i in range(len(MONTHS))
    }

    sales_rows = [
        r for r in data_rows
        if r[9] in COMPANIES and isinstance(r[2], (int, float))
    ]

    records = []
    for r in sales_rows:
        rec = {
            'cliente': (str(r[0]) or '').strip(),
            'data_pedido': r[1],
            'valor': float(r[2] or 0),
            'faturado': float(r[3] or 0),
            'saldo': float(r[4] or 0),
            'total_faturado': float(r[6] or 0),
            'comissao_pct': round(float(r[7] or 0) * 100),
            'valor_comissao': float(r[8] or 0),
            'empresa': r[9],
            'faturado_status': r[10],
            'faturamento': r[11],
            'parcelas': r[12],
        }
        for i, m in enumerate(MONTHS):
            rec[m] = float(r[MONTH_COL_START + i] or 0)
        records.append(rec)

    df = pd.DataFrame(records)
    df_juratoys = df[df['empresa'] == 'JURATOYS'].reset_index(drop=True)
    df_maped = df[df['empresa'] == 'MAPED'].reset_index(drop=True)

    monthly_juratoys = {m: float(df_juratoys[m].sum()) for m in MONTHS}
    monthly_maped = {m: float(df_maped[m].sum()) for m in MONTHS}

    by_rate: dict = defaultdict(lambda: {'count': 0, 'valor': 0.0, 'comissao': 0.0})
    for rec in records:
        pct = rec['comissao_pct']
        by_rate[pct]['count'] += 1
        by_rate[pct]['valor'] += rec['valor']
        by_rate[pct]['comissao'] += rec['valor_comissao']

    return {
        'kpis': kpis,
        'monthly_totals': monthly_totals,
        'monthly_juratoys': monthly_juratoys,
        'monthly_maped': monthly_maped,
        'by_rate': dict(by_rate),
        'df': df,
        'df_juratoys': df_juratoys,
        'df_maped': df_maped,
        'num_clients': len(df),
    }
```

- [ ] **Step 4: Run — expect PASS**

```
py -m pytest tests/test_data_loader.py -v
```
Expected: all 7 tests PASS.

- [ ] **Step 5: Commit**

```
git add data_loader.py tests/test_data_loader.py
git commit -m "feat: data loader — Excel reading, KPIs, DataFrames, monthly breakdown"
```

---

### Task 3: Logo Utils

**Files:**
- Create: `logo_utils.py`
- Create: `tests/test_logo_utils.py`

- [ ] **Step 1: Write failing tests — create tests/test_logo_utils.py**

```python
import numpy as np
import pytest
from PIL import Image
from logo_utils import remove_white_background, logo_to_bytes


@pytest.fixture
def white_bg_logo(tmp_path):
    img = Image.new('RGB', (100, 100), color=(255, 255, 255))
    pixels = img.load()
    for x in range(30, 70):
        for y in range(30, 70):
            pixels[x, y] = (27, 58, 107)  # navy blue center square
    path = str(tmp_path / 'test_logo.png')
    img.save(path)
    return path


def test_remove_white_background_returns_rgba(white_bg_logo):
    result = remove_white_background(white_bg_logo)
    assert result.mode == 'RGBA'


def test_white_pixels_become_transparent(white_bg_logo):
    result = remove_white_background(white_bg_logo)
    arr = np.array(result)
    assert arr[0, 0, 3] == 0  # corner was white → alpha=0


def test_dark_pixels_remain_opaque(white_bg_logo):
    result = remove_white_background(white_bg_logo)
    arr = np.array(result)
    assert arr[50, 50, 3] == 255  # center was navy → alpha=255


def test_logo_to_bytes_returns_png(white_bg_logo):
    result = logo_to_bytes(white_bg_logo)
    assert isinstance(result, bytes)
    assert result[:8] == b'\x89PNG\r\n\x1a\n'  # PNG magic bytes
```

- [ ] **Step 2: Run — expect FAIL**

```
py -m pytest tests/test_logo_utils.py -v
```
Expected: `ModuleNotFoundError: No module named 'logo_utils'`

- [ ] **Step 3: Create logo_utils.py**

```python
import io
import numpy as np
from PIL import Image


def remove_white_background(path: str, threshold: int = 240) -> Image.Image:
    img = Image.open(path).convert('RGBA')
    arr = np.array(img)
    r, g, b = arr[:, :, 0], arr[:, :, 1], arr[:, :, 2]
    white_mask = (r > threshold) & (g > threshold) & (b > threshold)
    arr[white_mask, 3] = 0
    return Image.fromarray(arr)


def logo_to_bytes(path: str) -> bytes:
    img = remove_white_background(path)
    buf = io.BytesIO()
    img.save(buf, format='PNG')
    buf.seek(0)
    return buf.read()
```

- [ ] **Step 4: Run — expect PASS**

```
py -m pytest tests/test_logo_utils.py -v
```
Expected: all 4 tests PASS.

- [ ] **Step 5: Commit**

```
git add logo_utils.py tests/test_logo_utils.py
git commit -m "feat: logo utils — Pillow white background removal"
```

---

### Task 4: Charts Module

**Files:**
- Create: `charts.py`
- Create: `tests/test_charts.py`

- [ ] **Step 1: Write failing tests — create tests/test_charts.py**

```python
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
    # MAIO/25 index 0 = 430 (max) → peak color; JUNHO/25 index 1 = 400 → base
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
    fig = chart_top10(data['df_juratoys'], 'JURATOYS')
    assert isinstance(fig, go.Figure)


def test_chart_maped_by_rate_is_figure(sample_excel):
    from data_loader import load_data
    data = load_data(sample_excel)
    fig = chart_maped_by_rate(data['df_maped'])
    assert isinstance(fig, go.Figure)


def test_chart_monthly_comparison_has_two_traces(sample_monthly_juratoys, sample_monthly_maped):
    fig = chart_monthly_comparison(sample_monthly_juratoys, sample_monthly_maped)
    assert isinstance(fig, go.Figure)
    assert len(fig.data) == 2
```

- [ ] **Step 2: Run — expect FAIL**

```
py -m pytest tests/test_charts.py -v
```
Expected: `ModuleNotFoundError: No module named 'charts'`

- [ ] **Step 3: Create charts.py**

```python
import plotly.graph_objects as go
import pandas as pd
from data_loader import MONTHS

BLUE = '#4F8EF7'
PURPLE = '#7C3AED'
PEAK = '#F59E0B'
BG = '#1A1F2E'
GRID = '#2D3748'
TEXT = '#E2E8F0'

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
    color = BLUE if empresa == 'JURATOYS' else PURPLE
    fig = go.Figure(go.Bar(
        x=top['valor'], y=top['cliente'],
        orientation='h',
        marker_color=color,
        text=[f'R$ {v:,.0f}' for v in top['valor']],
        textposition='outside',
        textfont=dict(color=TEXT, size=9),
    ))
    fig.update_layout(**_LAYOUT,
                      title=dict(text=f'Top 10 Clientes — {empresa}', font=dict(color=TEXT, size=14)),
                      height=380,
                      yaxis=dict(autorange='reversed', gridcolor=GRID, tickfont=dict(color=TEXT, size=9)))
    return fig


def chart_maped_by_rate(df_maped: pd.DataFrame) -> go.Figure:
    by_rate = df_maped.groupby('comissao_pct')['valor'].sum().reset_index()
    by_rate['label'] = by_rate['comissao_pct'].astype(str) + '%'
    fig = go.Figure(go.Pie(
        labels=by_rate['label'],
        values=by_rate['valor'],
        hole=0.4,
        marker=dict(colors=[BLUE, PURPLE, '#10B981', '#F59E0B', '#EF4444']),
        textfont=dict(color=TEXT),
    ))
    fig.update_layout(**_LAYOUT,
                      title=dict(text='MAPED — Distribuição por Taxa', font=dict(color=TEXT, size=14)))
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
    fig.update_layout(**_LAYOUT,
                      title=dict(text='Projeção Mensal — JURATOYS vs MAPED', font=dict(color=TEXT, size=14)),
                      legend=dict(font=dict(color=TEXT)),
                      xaxis=dict(tickangle=-45, gridcolor=GRID, tickfont=dict(color=TEXT)))
    return fig
```

- [ ] **Step 4: Run — expect PASS**

```
py -m pytest tests/test_charts.py -v
```
Expected: all 8 tests PASS.

- [ ] **Step 5: Commit**

```
git add charts.py tests/test_charts.py
git commit -m "feat: charts — 7 Plotly figures with dark theme and peak highlighting"
```

---

### Task 5: PDF Export

**Files:**
- Create: `pdf_export.py`
- Create: `tests/test_pdf_export.py`

- [ ] **Step 1: Write failing tests — create tests/test_pdf_export.py**

```python
import pytest
from PIL import Image
from pdf_export import generate_pdf
from data_loader import MONTHS


@pytest.fixture
def dummy_logo(tmp_path):
    img = Image.new('RGB', (200, 80), color=(255, 255, 255))
    path = str(tmp_path / 'logo.png')
    img.save(path)
    return path


def test_generate_pdf_returns_bytes(sample_kpis, sample_monthly,
                                    sample_monthly_juratoys, sample_monthly_maped,
                                    dummy_logo):
    result = generate_pdf(
        kpis=sample_kpis,
        monthly_totals=sample_monthly,
        monthly_juratoys=sample_monthly_juratoys,
        monthly_maped=sample_monthly_maped,
        logo_path=dummy_logo,
    )
    assert isinstance(result, bytes)
    assert len(result) > 1000


def test_generate_pdf_is_valid_pdf(sample_kpis, sample_monthly,
                                   sample_monthly_juratoys, sample_monthly_maped,
                                   dummy_logo):
    result = generate_pdf(
        kpis=sample_kpis,
        monthly_totals=sample_monthly,
        monthly_juratoys=sample_monthly_juratoys,
        monthly_maped=sample_monthly_maped,
        logo_path=dummy_logo,
    )
    assert result[:4] == b'%PDF'
```

- [ ] **Step 2: Run — expect FAIL**

```
py -m pytest tests/test_pdf_export.py -v
```
Expected: `ModuleNotFoundError: No module named 'pdf_export'`

- [ ] **Step 3: Create pdf_export.py**

```python
import io
import os
import tempfile
from datetime import datetime

import plotly.io as pio
from fpdf import FPDF

from charts import chart_monthly_comparison
from data_loader import MONTHS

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
        self.cell(0, 8, 'Projecao de Comissoes — WBL PRIME')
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
        img_bytes = pio.to_image(fig, format='png', width=750, height=320, scale=2)
        with tempfile.NamedTemporaryFile(suffix='.png', delete=False) as tmp:
            tmp.write(img_bytes)
            tmp_path = tmp.name
        if pdf.get_y() > 210:
            pdf.add_page()
        pdf.set_font('Helvetica', 'B', 12)
        pdf.set_text_color(*_NAVY)
        pdf.cell(0, 8, 'Grafico — Projecao por Empresa', ln=True)
        pdf.ln(2)
        pdf.image(tmp_path, x=10, w=185)
        os.unlink(tmp_path)
    except Exception:
        pdf.set_font('Helvetica', 'I', 9)
        pdf.set_text_color(*_DGRAY)
        pdf.cell(0, 8, '(grafico indisponivel — instale kaleido para exportar graficos)', ln=True)

    return bytes(pdf.output())
```

- [ ] **Step 4: Run — expect PASS**

```
py -m pytest tests/test_pdf_export.py -v
```
Expected: both tests PASS (kaleido chart rendering may take ~5s).

- [ ] **Step 5: Commit**

```
git add pdf_export.py tests/test_pdf_export.py
git commit -m "feat: PDF export — fpdf2 with logo, KPI summary, monthly table, chart"
```

---

### Task 6: Main Dashboard — dashboard.py

**Files:**
- Create: `dashboard.py`

- [ ] **Step 1: Create dashboard.py**

```python
import os
import datetime
import pandas as pd
import streamlit as st

from data_loader import load_data, MONTHS, EXCEL_PATH
from charts import (
    chart_monthly_totals,
    chart_empresa_donut,
    chart_by_rate,
    chart_monthly_empresa,
    chart_top10,
    chart_maped_by_rate,
    chart_monthly_comparison,
)
from pdf_export import generate_pdf
from logo_utils import logo_to_bytes

LOGO_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'logo_wbl.png')

st.set_page_config(
    page_title='Dashboard WBL PRIME',
    page_icon='📊',
    layout='wide',
    initial_sidebar_state='expanded',
)

st.markdown("""
<style>
[data-testid="stAppViewContainer"] { background-color: #0D1117; }
[data-testid="stSidebar"] { background-color: #1A1F2E; border-right: 1px solid #2D3748; }
[data-testid="stSidebar"] * { color: #E2E8F0 !important; }
[data-testid="stTabs"] button { color: #A0AEC0; font-weight: 600; font-size: 0.95rem; }
[data-testid="stTabs"] button[aria-selected="true"] {
    color: #4F8EF7; border-bottom: 2px solid #4F8EF7;
}
.metric-card {
    background: linear-gradient(135deg, #1A1F2E 0%, #2D3748 100%);
    border: 1px solid #4F8EF7;
    border-radius: 12px;
    padding: 18px 12px;
    text-align: center;
    margin-bottom: 8px;
}
.metric-value { font-size: 1.6rem; font-weight: 800; color: #4F8EF7; }
.metric-value-purple { font-size: 1.6rem; font-weight: 800; color: #7C3AED; }
.metric-label { font-size: 0.8rem; color: #A0AEC0; margin-top: 4px; }
.metric-icon { font-size: 1.5rem; margin-bottom: 4px; }
h1, h2, h3 { color: #E2E8F0 !important; }
p, div { color: #CBD5E0; }
[data-testid="stDataFrame"] { background-color: #1A1F2E; }
.stButton > button {
    background: linear-gradient(135deg, #1B3A6B, #4F8EF7);
    color: white; border: none; border-radius: 8px;
    font-weight: 600; padding: 8px 20px;
}
</style>
""", unsafe_allow_html=True)


@st.cache_data(ttl=30)
def get_data():
    return load_data()


def _card(icon: str, label: str, value: str, color_class: str = 'metric-value') -> str:
    return (
        f'<div class="metric-card">'
        f'<div class="metric-icon">{icon}</div>'
        f'<div class="{color_class}">{value}</div>'
        f'<div class="metric-label">{label}</div>'
        f'</div>'
    )


def render_sidebar():
    with st.sidebar:
        if os.path.exists(LOGO_PATH):
            st.image(logo_to_bytes(LOGO_PATH), use_column_width=True)
        st.divider()
        st.markdown('### Análise de Comissões')
        st.caption(f'Arquivo: {os.path.basename(EXCEL_PATH)}')
        st.divider()
        if st.button('🔄 Atualizar Dados'):
            st.cache_data.clear()
            st.rerun()
        st.caption('Auto-atualiza a cada 30 segundos')


def render_kpi_row(kpis: dict, num_clients: int):
    cols = st.columns(5)
    cards = [
        ('💰', 'Total Vendido',    f"R$ {kpis['total_vendido']:,.2f}".replace(',', '.', 1).replace('.', ',', 1)),
        ('🏆', 'Total Comissão',   f"R$ {kpis['total_comissao']:,.2f}".replace(',', '.', 1).replace('.', ',', 1)),
        ('✅', 'Total Faturado',   f"R$ {kpis['total_faturado']:,.2f}".replace(',', '.', 1).replace('.', ',', 1)),
        ('⏳', 'Saldo a Receber',  f"R$ {kpis['saldo_receber']:,.2f}".replace(',', '.', 1).replace('.', ',', 1)),
        ('👥', 'Nº Clientes',      str(num_clients)),
    ]
    for col, (icon, label, value) in zip(cols, cards):
        col.markdown(_card(icon, label, value), unsafe_allow_html=True)


def render_empresa_kpis(df, color_class: str):
    cols = st.columns(3)
    items = [
        ('💵', 'Total Vendido',  f"R$ {df['valor'].sum():,.2f}"),
        ('💸', 'Total Comissão', f"R$ {df['valor_comissao'].sum():,.2f}"),
        ('📦', 'Nº Pedidos',     str(len(df))),
    ]
    for col, (icon, label, value) in zip(cols, items):
        col.markdown(_card(icon, label, value, color_class), unsafe_allow_html=True)


def render_table(df: pd.DataFrame):
    cols_map = {
        'cliente': 'Cliente',
        'data_pedido': 'Data Pedido',
        'valor': 'Valor (R$)',
        'comissao_pct': 'Comissão %',
        'valor_comissao': 'Valor Comissão (R$)',
        'parcelas': 'Parcelas',
        'faturamento': 'Faturamento',
    }
    display = df[list(cols_map)].rename(columns=cols_map).copy()
    display['Valor (R$)'] = display['Valor (R$)'].map('{:,.2f}'.format)
    display['Valor Comissão (R$)'] = display['Valor Comissão (R$)'].map('{:,.2f}'.format)
    display['Comissão %'] = display['Comissão %'].astype(str) + '%'
    st.dataframe(display, use_container_width=True, hide_index=True)


def main():
    render_sidebar()

    try:
        data = get_data()
    except FileNotFoundError:
        st.error(f'Arquivo não encontrado: `{EXCEL_PATH}`')
        st.info('Verifique se o arquivo Excel está no caminho correto e tente novamente.')
        st.stop()

    tab1, tab2, tab3, tab4 = st.tabs([
        '📊  Resumo Geral',
        '🔵  JURATOYS',
        '🟣  MAPED',
        '📅  Projeção Mensal',
    ])

    # ── Resumo Geral ──────────────────────────────────────────────────────────
    with tab1:
        st.markdown('## Resumo Geral — WBL PRIME')
        render_kpi_row(data['kpis'], data['num_clients'])
        st.markdown('---')
        c1, c2 = st.columns([2, 1])
        with c1:
            st.plotly_chart(chart_monthly_totals(data['monthly_totals']),
                            use_container_width=True)
        with c2:
            st.plotly_chart(chart_empresa_donut(data['df']),
                            use_container_width=True)
        st.plotly_chart(chart_by_rate(data['by_rate']), use_container_width=True)

    # ── JURATOYS ──────────────────────────────────────────────────────────────
    with tab2:
        st.markdown('## JURATOYS')
        render_empresa_kpis(data['df_juratoys'], 'metric-value')
        st.markdown('---')
        st.plotly_chart(
            chart_monthly_empresa(data['monthly_juratoys'], 'JURATOYS', '#4F8EF7'),
            use_container_width=True,
        )
        c1, c2 = st.columns([1, 1])
        with c1:
            st.plotly_chart(chart_top10(data['df_juratoys'], 'JURATOYS'),
                            use_container_width=True)
        with c2:
            st.markdown('#### Clientes')
            render_table(data['df_juratoys'])

    # ── MAPED ─────────────────────────────────────────────────────────────────
    with tab3:
        st.markdown('## MAPED')
        render_empresa_kpis(data['df_maped'], 'metric-value-purple')
        st.markdown('---')
        st.plotly_chart(
            chart_monthly_empresa(data['monthly_maped'], 'MAPED', '#7C3AED'),
            use_container_width=True,
        )
        c1, c2 = st.columns([1, 1])
        with c1:
            st.plotly_chart(chart_maped_by_rate(data['df_maped']),
                            use_container_width=True)
        with c2:
            st.plotly_chart(chart_top10(data['df_maped'], 'MAPED'),
                            use_container_width=True)
        st.markdown('#### Clientes')
        render_table(data['df_maped'])

    # ── Projeção Mensal ───────────────────────────────────────────────────────
    with tab4:
        st.markdown('## Projeção Mensal de Comissões')
        st.plotly_chart(
            chart_monthly_comparison(data['monthly_juratoys'], data['monthly_maped']),
            use_container_width=True,
        )

        proj = pd.DataFrame({
            'Mês': MONTHS,
            'JURATOYS (R$)': [f"{data['monthly_juratoys'].get(m, 0):,.2f}" for m in MONTHS],
            'MAPED (R$)':    [f"{data['monthly_maped'].get(m, 0):,.2f}" for m in MONTHS],
            'Total (R$)':    [f"{data['monthly_totals'].get(m, 0):,.2f}" for m in MONTHS],
        })
        st.dataframe(proj, use_container_width=True, hide_index=True)

        st.markdown('---')
        st.markdown('### 📄 Exportar Relatório PDF')
        if st.button('⬇️ Gerar PDF — Projeção Mensal'):
            with st.spinner('Gerando PDF...'):
                pdf_bytes = generate_pdf(
                    kpis=data['kpis'],
                    monthly_totals=data['monthly_totals'],
                    monthly_juratoys=data['monthly_juratoys'],
                    monthly_maped=data['monthly_maped'],
                    logo_path=LOGO_PATH,
                )
            filename = f"projecao_wbl_{datetime.datetime.now().strftime('%Y%m%d')}.pdf"
            st.download_button(
                label='📥 Clique aqui para baixar o PDF',
                data=pdf_bytes,
                file_name=filename,
                mime='application/pdf',
            )


if __name__ == '__main__':
    main()
```

- [ ] **Step 2: Run the dashboard**

```
py -m streamlit run dashboard.py
```
Expected: browser opens at `http://localhost:8501`, dark navy theme, WBL PRIME logo in sidebar.

- [ ] **Step 3: Verify Tab 1 — Resumo Geral**

Check in browser:
- 5 KPI cards: Total Vendido = R$ 1.415.671,85 ✓, Total Comissão = R$ 78.095,95 ✓
- Bar chart: 14 meses, mês de pico em âmbar
- Donut: JURATOYS vs MAPED
- Barras agrupadas: taxas 4%, 5%, 6%, 7%, 8%

- [ ] **Step 4: Verify Tab 2 — JURATOYS**

Check in browser:
- 3 cards com totais JURATOYS
- Bar chart mensal com pico destacado
- Top 10 clientes horizontal
- Tabela de clientes com todas as colunas

- [ ] **Step 5: Verify Tab 3 — MAPED**

Check in browser:
- 3 cards com totais MAPED
- Bar chart mensal com pico destacado em âmbar
- Pizza mostrando distribuição 4%/5%/6%/7% dentro da MAPED
- Top 10 clientes MAPED
- Tabela completa MAPED

- [ ] **Step 6: Verify Tab 4 — Projeção Mensal + PDF**

Check in browser:
- Linha comparativa JURATOYS vs MAPED nos 14 meses
- Tabela com todos os 14 meses e breakdown
- Clicar em "Gerar PDF" → arquivo baixa → abrir e verificar: logo no cabeçalho, resumo executivo, tabela com totais, gráfico embutido

- [ ] **Step 7: Verify sidebar logo**

Logo WBL PRIME aparece no topo da sidebar com fundo transparente sobre o dark navy.

- [ ] **Step 8: Verify auto-refresh**

Salvar uma pequena mudança no Excel → aguardar 30 segundos → dashboard atualiza automaticamente.

- [ ] **Step 9: Commit**

```
git add dashboard.py
git commit -m "feat: dashboard — 4 tabs, dark theme, sidebar logo, PDF download, auto-refresh"
```

---

### Task 7: Full test suite + final commit

**Files:** none (just running tests)

- [ ] **Step 1: Run all tests**

```
py -m pytest tests/ -v
```
Expected: 19 tests PASS, 0 failures.

- [ ] **Step 2: Final commit**

```
git add .
git commit -m "chore: all 19 tests passing — dashboard WBL PRIME complete"
```

---

## Self-Review

**Spec coverage check:**
- ✅ Excel path `D:\Downloads\CONTROLE DE COMISSÃO.xlsx atual.xlsx` — hardcoded in `data_loader.py`
- ✅ TOTAL row used for KPIs — Task 2
- ✅ All 5 commission rates (4–8%) — `chart_by_rate` in Task 4
- ✅ Aba 1 Resumo: 5 cards + monthly bar + donut + grouped bar by rate — Task 6
- ✅ Aba 2 JURATOYS: 3 cards + monthly bar (peak highlighted) + top 10 + table — Task 6
- ✅ Aba 3 MAPED: 3 cards + monthly bar (peak highlighted) + rate pie + top 10 + table — Task 6
- ✅ Aba 4 Projeção: comparison line chart + table + PDF button — Task 6
- ✅ Logo sidebar (transparent) — `logo_utils.py` Task 3 + `dashboard.py` Task 6
- ✅ Logo in PDF header — `pdf_export.py` Task 5
- ✅ PDF: KPI summary + monthly table + chart image — Task 5
- ✅ Auto-refresh 30s + manual refresh button — `@st.cache_data(ttl=30)` + button in Task 6
- ✅ `instalar.bat` / `iniciar.bat` — Task 1
- ✅ Dark navy theme CSS — Task 6
