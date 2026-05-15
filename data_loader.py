import logging
import openpyxl
import pandas as pd
from collections import defaultdict

logger = logging.getLogger(__name__)

EXCEL_PATH = r'D:\Downloads\CONTROLE DE COMISSÃO.xlsx atual.xlsx'
SHEET_NAME = 'Planilha1'
COMPANIES = ('JURATOYS', 'MAPED')

MONTHS = [
    'MAIO/25', 'JUNHO/25', 'JULHO/25', 'AGOSTO/25', 'SETEMBRO/25',
    'OUTUBRO/25', 'NOVEMBRO/25', 'DEZEMBRO/25', 'JAN/26', 'FEV/26',
    'MARÇO/26', 'ABRIL/26', 'MAIO/26', 'JUNHO/26',
]
MONTH_COL_START = 13


class Col:
    CLIENTE     = 0
    DATA        = 1
    VALOR       = 2
    FATURADO    = 3
    SALDO       = 4
    TOTAL_FAT   = 6
    COM_PCT     = 7
    COM_VAL     = 8
    EMPRESA     = 9
    FAT_STATUS  = 10
    FATURAMENTO = 11
    PARCELAS    = 12


def load_data(path: str = EXCEL_PATH) -> dict:
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except FileNotFoundError:
        raise FileNotFoundError(f"Arquivo Excel não encontrado: {path}")
    if SHEET_NAME not in wb.sheetnames:
        wb.close()
        raise ValueError(f"Aba '{SHEET_NAME}' não encontrada no arquivo.")

    ws = wb[SHEET_NAME]
    all_rows = [r for r in ws.iter_rows(values_only=True) if any(v is not None for v in r)]
    wb.close()

    data_rows = all_rows[1:]  # skip header

    total_row = next((r for r in data_rows if r[Col.CLIENTE] == 'TOTAL'), None)
    if total_row is None:
        logger.warning("Linha TOTAL não encontrada — KPIs serão zerados.")

    kpis = {
        'total_vendido': float(total_row[Col.VALOR] or 0) if total_row else 0.0,
        'total_faturado': float(total_row[Col.TOTAL_FAT] or 0) if total_row else 0.0,
        'saldo_receber': float(total_row[Col.SALDO] or 0) if total_row else 0.0,
        'total_comissao': float(total_row[Col.COM_VAL] or 0) if total_row else 0.0,
    }

    monthly_totals = {
        MONTHS[i]: float(total_row[MONTH_COL_START + i] or 0) if total_row else 0.0
        for i in range(len(MONTHS))
    }

    sales_rows = [
        r for r in data_rows
        if r[Col.EMPRESA] in COMPANIES and isinstance(r[Col.VALOR], (int, float))
    ]

    records = []
    for r in sales_rows:
        rec = {
            'cliente': r[Col.CLIENTE].strip() if r[Col.CLIENTE] is not None else '',
            'data_pedido': r[Col.DATA],
            'valor': float(r[Col.VALOR] or 0),
            'faturado': float(r[Col.FATURADO] or 0),
            'saldo': float(r[Col.SALDO] or 0),
            'total_faturado': float(r[Col.TOTAL_FAT] or 0),
            'comissao_pct': round(float(r[Col.COM_PCT] or 0) * 100),
            'valor_comissao': float(r[Col.COM_VAL] or 0),
            'empresa': r[Col.EMPRESA],
            'faturado_status': r[Col.FAT_STATUS],
            'faturamento': r[Col.FATURAMENTO],
            'parcelas': r[Col.PARCELAS],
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
