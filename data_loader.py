import json
import logging
import os
import openpyxl
import pandas as pd
from collections import defaultdict

logger = logging.getLogger(__name__)

# ── Constantes padrão ─────────────────────────────────────────────────────────
EXCEL_PATH = r'D:\Downloads\CONTROLE DE COMISSÃO.xlsx atual.xlsx'
SHEET_NAME = 'Planilha1'
COMPANIES  = ('JURATOYS', 'MAPED')

MONTHS = [
    'MAIO/25', 'JUNHO/25', 'JULHO/25', 'AGOSTO/25', 'SETEMBRO/25',
    'OUTUBRO/25', 'NOVEMBRO/25', 'DEZEMBRO/25', 'JAN/26', 'FEV/26',
    'MARÇO/26', 'ABRIL/26', 'MAIO/26', 'JUNHO/26',
]
MONTH_COL_START = 13

# Mapeamento meses → nomes de colunas válidos para SQL
MONTH_SQL_COLS = {
    'MAIO/25': 'maio_25', 'JUNHO/25': 'junho_25', 'JULHO/25': 'julho_25',
    'AGOSTO/25': 'agosto_25', 'SETEMBRO/25': 'setembro_25', 'OUTUBRO/25': 'outubro_25',
    'NOVEMBRO/25': 'novembro_25', 'DEZEMBRO/25': 'dezembro_25', 'JAN/26': 'jan_26',
    'FEV/26': 'fev_26', 'MARÇO/26': 'marco_26', 'ABRIL/26': 'abril_26',
    'MAIO/26': 'maio_26', 'JUNHO/26': 'junho_26',
}

CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'config.json')

_DEFAULT_CONFIG = {
    'source': 'excel',
    'excel':  {'path': EXCEL_PATH, 'sheet': SHEET_NAME},
    'sqlite': {'path': os.path.join(os.path.dirname(os.path.abspath(__file__)), 'banco_comissoes.db')},
    'mysql':  {
        'host': 'localhost', 'port': 3306,
        'database': '', 'user': '', 'password': '',
        'query': 'SELECT * FROM comissoes',
    },
}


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


# ── Config ────────────────────────────────────────────────────────────────────

def load_config() -> dict:
    if os.path.exists(CONFIG_PATH):
        with open(CONFIG_PATH, 'r', encoding='utf-8') as f:
            cfg = json.load(f)
        # Garante chaves ausentes com defaults
        for k, v in _DEFAULT_CONFIG.items():
            cfg.setdefault(k, v)
        return cfg
    return _DEFAULT_CONFIG.copy()


def save_config(config: dict) -> None:
    with open(CONFIG_PATH, 'w', encoding='utf-8') as f:
        json.dump(config, f, indent=2, ensure_ascii=False)


# ── Loader Excel ──────────────────────────────────────────────────────────────

def _load_from_excel(path: str, sheet: str) -> dict:
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except FileNotFoundError:
        raise FileNotFoundError(f"Arquivo Excel não encontrado: {path}")
    if sheet not in wb.sheetnames:
        wb.close()
        raise ValueError(f"Aba '{sheet}' não encontrada no arquivo.")

    ws = wb[sheet]
    all_rows = [r for r in ws.iter_rows(values_only=True) if any(v is not None for v in r)]
    wb.close()

    data_rows = all_rows[1:]
    total_row = next((r for r in data_rows if r[Col.CLIENTE] == 'TOTAL'), None)
    if total_row is None:
        logger.warning("Linha TOTAL não encontrada — KPIs serão calculados da base.")

    if total_row is not None:
        kpis = {
            'total_vendido':  float(total_row[Col.VALOR]    or 0),
            'total_faturado': float(total_row[Col.TOTAL_FAT] or 0),
            'saldo_receber':  float(total_row[Col.SALDO]     or 0),
            'total_comissao': float(total_row[Col.COM_VAL]   or 0),
        }
        monthly_totals = {
            MONTHS[i]: float(total_row[MONTH_COL_START + i] or 0)
            for i in range(len(MONTHS))
        }
    else:
        kpis = {'total_vendido': 0.0, 'total_faturado': 0.0,
                'saldo_receber': 0.0, 'total_comissao': 0.0}
        monthly_totals = {m: 0.0 for m in MONTHS}

    sales_rows = [
        r for r in data_rows
        if r[Col.EMPRESA] in COMPANIES and isinstance(r[Col.VALOR], (int, float))
    ]

    records = []
    for r in sales_rows:
        rec = {
            'cliente':       r[Col.CLIENTE].strip() if r[Col.CLIENTE] is not None else '',
            'data_pedido':   r[Col.DATA],
            'valor':         float(r[Col.VALOR]       or 0),
            'faturado':      float(r[Col.FATURADO]    or 0),
            'saldo':         float(r[Col.SALDO]       or 0),
            'total_faturado':float(r[Col.TOTAL_FAT]   or 0),
            'comissao_pct':  round(float(r[Col.COM_PCT] or 0) * 100),
            'valor_comissao':float(r[Col.COM_VAL]     or 0),
            'empresa':       r[Col.EMPRESA],
            'faturado_status': r[Col.FAT_STATUS],
            'faturamento':   r[Col.FATURAMENTO],
            'parcelas':      r[Col.PARCELAS],
        }
        for i, m in enumerate(MONTHS):
            rec[m] = float(r[MONTH_COL_START + i] or 0)
        records.append(rec)

    return _build_result(records, kpis, monthly_totals)


# ── Loader SQLite ─────────────────────────────────────────────────────────────

def _load_from_sqlite(cfg: dict) -> dict:
    import sqlite3
    path = cfg.get('path', os.path.join(os.path.dirname(os.path.abspath(__file__)), 'banco_comissoes.db'))
    if not os.path.exists(path):
        raise FileNotFoundError(f"Banco SQLite não encontrado: {path}\nExecute: py excel_para_banco.py")

    conn = sqlite3.connect(path)
    conn.row_factory = sqlite3.Row

    # KPIs da tabela meta_kpis (valores autoritativos vindos do Excel)
    cur = conn.cursor()
    cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='meta_kpis'")
    has_meta = cur.fetchone() is not None
    kpis = {'total_vendido': 0.0, 'total_faturado': 0.0, 'saldo_receber': 0.0, 'total_comissao': 0.0}
    monthly_totals = {m: 0.0 for m in MONTHS}

    if has_meta:
        cur.execute('SELECT * FROM meta_kpis LIMIT 1')
        row = cur.fetchone()
        if row:
            kpis = {
                'total_vendido':  float(row['total_vendido']  or 0),
                'total_faturado': float(row['total_faturado'] or 0),
                'saldo_receber':  float(row['saldo_receber']  or 0),
                'total_comissao': float(row['total_comissao'] or 0),
            }
            monthly_totals = {m: float(row[MONTH_SQL_COLS[m]] or 0) for m in MONTHS}

    cur.execute('SELECT * FROM comissoes')
    rows = [dict(r) for r in cur.fetchall()]
    conn.close()

    records = []
    for row in rows:
        empresa = str(row.get('empresa', '') or '')
        if empresa not in COMPANIES:
            continue
        valor = float(row.get('valor', 0) or 0)
        if valor == 0:
            continue

        raw_pct = float(row.get('comissao_pct', 0) or 0)
        comissao_pct = round(raw_pct * 100) if raw_pct <= 1.0 else int(raw_pct)

        rec = {
            'cliente':        str(row.get('cliente', '') or '').strip(),
            'data_pedido':    row.get('data_pedido'),
            'valor':          valor,
            'faturado':       float(row.get('faturado', 0) or 0),
            'saldo':          float(row.get('saldo', 0) or 0),
            'total_faturado': float(row.get('total_faturado', 0) or 0),
            'comissao_pct':   comissao_pct,
            'valor_comissao': float(row.get('valor_comissao', 0) or 0),
            'empresa':        empresa,
            'faturado_status':row.get('faturado_status'),
            'faturamento':    row.get('faturamento'),
            'parcelas':       row.get('parcelas'),
        }
        for month, col in MONTH_SQL_COLS.items():
            rec[month] = float(row.get(col, 0) or 0)
        records.append(rec)

    # Se não havia meta_kpis, calcula da base
    if not has_meta and records:
        import pandas as _pd
        _df = _pd.DataFrame(records)
        kpis = {
            'total_vendido':  float(_df['valor'].sum()),
            'total_faturado': float(_df['total_faturado'].sum()),
            'saldo_receber':  float(_df['saldo'].sum()),
            'total_comissao': float(_df['valor_comissao'].sum()),
        }
        monthly_totals = {m: float(_df[m].sum()) for m in MONTHS}

    return _build_result(records, kpis, monthly_totals)


# ── Loader MySQL ──────────────────────────────────────────────────────────────

def test_mysql_connection(cfg: dict) -> str:
    """Testa a conexão MySQL. Retorna '' se OK, mensagem de erro se falhar."""
    try:
        import mysql.connector
    except ImportError:
        return "mysql-connector-python não instalado. Execute: py -m pip install mysql-connector-python"
    try:
        conn = mysql.connector.connect(
            host=cfg['host'], port=int(cfg['port']),
            database=cfg['database'], user=cfg['user'], password=cfg['password'],
            connection_timeout=5,
        )
        conn.close()
        return ''
    except Exception as e:
        return str(e)


def _load_from_mysql(cfg: dict) -> dict:
    try:
        import mysql.connector
    except ImportError:
        raise ImportError(
            "mysql-connector-python não instalado.\n"
            "Execute no terminal: py -m pip install mysql-connector-python"
        )

    conn = mysql.connector.connect(
        host=cfg['host'], port=int(cfg['port']),
        database=cfg['database'], user=cfg['user'], password=cfg['password'],
    )
    cursor = conn.cursor(dictionary=True)
    cursor.execute(cfg['query'])
    rows = cursor.fetchall()
    cursor.close()
    conn.close()

    records = []
    for row in rows:
        empresa = str(row.get('empresa', '') or '')
        if empresa not in COMPANIES:
            continue
        valor = float(row.get('valor', 0) or 0)
        if valor == 0:
            continue

        raw_pct = float(row.get('comissao_pct', 0) or 0)
        comissao_pct = round(raw_pct * 100) if raw_pct <= 1.0 else int(raw_pct)

        rec = {
            'cliente':        str(row.get('cliente', '') or '').strip(),
            'data_pedido':    row.get('data_pedido'),
            'valor':          valor,
            'faturado':       float(row.get('faturado', 0) or 0),
            'saldo':          float(row.get('saldo', 0) or 0),
            'total_faturado': float(row.get('total_faturado', 0) or 0),
            'comissao_pct':   comissao_pct,
            'valor_comissao': float(row.get('valor_comissao', 0) or 0),
            'empresa':        empresa,
            'faturado_status':row.get('faturado_status'),
            'faturamento':    row.get('faturamento'),
            'parcelas':       row.get('parcelas'),
        }
        for month, col in MONTH_SQL_COLS.items():
            rec[month] = float(row.get(col, 0) or 0)
        records.append(rec)

    # KPIs calculados da base (sem linha TOTAL)
    df_all = pd.DataFrame(records) if records else pd.DataFrame()
    if not df_all.empty:
        kpis = {
            'total_vendido':  float(df_all['valor'].sum()),
            'total_faturado': float(df_all['total_faturado'].sum()),
            'saldo_receber':  float(df_all['saldo'].sum()),
            'total_comissao': float(df_all['valor_comissao'].sum()),
        }
        monthly_totals = {m: float(df_all[m].sum()) for m in MONTHS}
    else:
        kpis = {'total_vendido': 0.0, 'total_faturado': 0.0,
                'saldo_receber': 0.0, 'total_comissao': 0.0}
        monthly_totals = {m: 0.0 for m in MONTHS}

    return _build_result(records, kpis, monthly_totals)


# ── Montagem do resultado ─────────────────────────────────────────────────────

def _build_result(records: list, kpis: dict, monthly_totals: dict) -> dict:
    _empty_cols = ['cliente', 'data_pedido', 'valor', 'faturado', 'saldo',
                   'total_faturado', 'comissao_pct', 'valor_comissao',
                   'empresa', 'faturado_status', 'faturamento', 'parcelas'] + MONTHS

    df = pd.DataFrame(records) if records else pd.DataFrame(columns=_empty_cols)
    df_juratoys = df[df['empresa'] == 'JURATOYS'].reset_index(drop=True) if not df.empty else pd.DataFrame(columns=_empty_cols)
    df_maped    = df[df['empresa'] == 'MAPED'].reset_index(drop=True)    if not df.empty else pd.DataFrame(columns=_empty_cols)

    monthly_juratoys = {m: float(df_juratoys[m].sum()) if not df_juratoys.empty else 0.0 for m in MONTHS}
    monthly_maped    = {m: float(df_maped[m].sum())    if not df_maped.empty    else 0.0 for m in MONTHS}

    by_rate: dict = defaultdict(lambda: {'count': 0, 'valor': 0.0, 'comissao': 0.0})
    for rec in records:
        pct = rec['comissao_pct']
        by_rate[pct]['count']    += 1
        by_rate[pct]['valor']    += rec['valor']
        by_rate[pct]['comissao'] += rec['valor_comissao']

    return {
        'kpis':             kpis,
        'monthly_totals':   monthly_totals,
        'monthly_juratoys': monthly_juratoys,
        'monthly_maped':    monthly_maped,
        'by_rate':          dict(by_rate),
        'df':               df,
        'df_juratoys':      df_juratoys,
        'df_maped':         df_maped,
        'num_clients':      len(df),
    }


# ── Ponto de entrada ──────────────────────────────────────────────────────────

def load_data(path: str = None, sheet: str = None) -> dict:
    """Carrega dados conforme config.json (Excel, SQLite ou MySQL).

    path/sheet: se informados, força carregamento do Excel
                (usado pelos testes automatizados).
    """
    if path is not None:
        return _load_from_excel(path, sheet or SHEET_NAME)

    cfg    = load_config()
    source = cfg.get('source', 'excel')

    if source == 'sqlite':
        return _load_from_sqlite(cfg.get('sqlite', {}))

    if source == 'mysql':
        return _load_from_mysql(cfg['mysql'])

    excel_cfg = cfg.get('excel', {})
    return _load_from_excel(
        excel_cfg.get('path', EXCEL_PATH),
        excel_cfg.get('sheet', SHEET_NAME),
    )
