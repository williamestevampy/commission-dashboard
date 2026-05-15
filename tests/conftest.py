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
