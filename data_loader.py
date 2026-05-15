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
