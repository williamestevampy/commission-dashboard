"""
Converte o arquivo Excel de comissões para:
  1. banco_comissoes.db  — SQLite (usa imediatamente, sem servidor)
  2. comissoes_mysql.sql — dump MySQL/MariaDB para importar quando tiver servidor

Uso:
  py excel_para_banco.py
  py excel_para_banco.py --excel "D:\\outro\\arquivo.xlsx"
  py excel_para_banco.py --excel "..." --sheet "Planilha2"
"""
import argparse
import os
import sqlite3
import sys
from datetime import date, datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
# Garante UTF-8 no terminal Windows
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

from data_loader import (
    load_config, save_config, _load_from_excel,
    MONTHS, MONTH_SQL_COLS, EXCEL_PATH, SHEET_NAME,
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SQLITE_PATH = os.path.join(BASE_DIR, 'banco_comissoes.db')
MYSQL_DUMP  = os.path.join(BASE_DIR, 'comissoes_mysql.sql')

# ── Schema ─────────────────────────────────────────────────────────────────────
_MONTH_COLS_SQL = ', '.join(f'{col} REAL DEFAULT 0' for col in MONTH_SQL_COLS.values())

_CREATE_COMISSOES = f"""
CREATE TABLE IF NOT EXISTS comissoes (
    id               INTEGER PRIMARY KEY AUTOINCREMENT,
    cliente          TEXT,
    data_pedido      TEXT,
    valor            REAL DEFAULT 0,
    faturado         REAL DEFAULT 0,
    saldo            REAL DEFAULT 0,
    total_faturado   REAL DEFAULT 0,
    comissao_pct     REAL DEFAULT 0,
    valor_comissao   REAL DEFAULT 0,
    empresa          TEXT,
    faturado_status  TEXT,
    faturamento      TEXT,
    parcelas         INTEGER DEFAULT 0,
    {_MONTH_COLS_SQL}
)
""".strip()

_CREATE_META_KPIS = f"""
CREATE TABLE IF NOT EXISTS meta_kpis (
    id               INTEGER PRIMARY KEY,
    total_vendido    REAL DEFAULT 0,
    total_faturado   REAL DEFAULT 0,
    saldo_receber    REAL DEFAULT 0,
    total_comissao   REAL DEFAULT 0,
    {_MONTH_COLS_SQL.replace('REAL DEFAULT 0', 'REAL DEFAULT 0').replace(', ', ',\n    ')}
)
""".strip()


def _fmt_date(val) -> str:
    if val is None:
        return ''
    if isinstance(val, (datetime, date)):
        return val.strftime('%Y-%m-%d')
    return str(val)


def _escape_sql(val) -> str:
    if val is None:
        return 'NULL'
    if isinstance(val, (int, float)):
        return str(val)
    if isinstance(val, (datetime, date)):
        return f"'{_fmt_date(val)}'"
    s = str(val).replace("'", "''")
    return f"'{s}'"


# ── SQLite ─────────────────────────────────────────────────────────────────────

def criar_sqlite(data: dict) -> None:
    if os.path.exists(SQLITE_PATH):
        os.remove(SQLITE_PATH)

    conn = sqlite3.connect(SQLITE_PATH)
    cur  = conn.cursor()
    cur.execute(_CREATE_COMISSOES)
    cur.execute(_CREATE_META_KPIS)

    month_cols = list(MONTH_SQL_COLS.values())
    cols_insert = (
        'cliente, data_pedido, valor, faturado, saldo, total_faturado, '
        'comissao_pct, valor_comissao, empresa, faturado_status, faturamento, parcelas, '
        + ', '.join(month_cols)
    )
    placeholders = ', '.join(['?'] * (12 + len(month_cols)))

    rows_sqlite = []
    for rec in data['df'].to_dict('records'):
        comissao_pct_decimal = rec['comissao_pct'] / 100.0  # armazena como 0.08
        rows_sqlite.append((
            rec['cliente'],
            _fmt_date(rec['data_pedido']),
            rec['valor'],
            rec['faturado'],
            rec['saldo'],
            rec['total_faturado'],
            comissao_pct_decimal,
            rec['valor_comissao'],
            rec['empresa'],
            str(rec['faturado_status']) if rec['faturado_status'] else None,
            _fmt_date(rec['faturamento']),
            rec['parcelas'] if isinstance(rec['parcelas'], int) else None,
            *[rec.get(m, 0) for m in MONTHS],
        ))

    cur.executemany(
        f'INSERT INTO comissoes ({cols_insert}) VALUES ({placeholders})',
        rows_sqlite,
    )

    # meta_kpis — valores autoritativos do Excel (linha TOTAL)
    kpis = data['kpis']
    mt   = data['monthly_totals']
    kpi_vals = (
        1,  # id fixo
        kpis['total_vendido'],
        kpis['total_faturado'],
        kpis['saldo_receber'],
        kpis['total_comissao'],
        *[mt.get(m, 0) for m in MONTHS],
    )
    kpi_cols = (
        'id, total_vendido, total_faturado, saldo_receber, total_comissao, '
        + ', '.join(month_cols)
    )
    kpi_ph = ', '.join(['?'] * len(kpi_vals))
    cur.execute(f'INSERT OR REPLACE INTO meta_kpis ({kpi_cols}) VALUES ({kpi_ph})', kpi_vals)

    conn.commit()
    conn.close()


# ── MySQL dump ─────────────────────────────────────────────────────────────────

def gerar_mysql_dump(data: dict) -> None:
    month_cols_def = ',\n  '.join(f'`{col}` DECIMAL(12,2) DEFAULT 0' for col in MONTH_SQL_COLS.values())

    create_comissoes_mysql = f"""
CREATE TABLE IF NOT EXISTS `comissoes` (
  `id`              INT AUTO_INCREMENT PRIMARY KEY,
  `cliente`         VARCHAR(300),
  `data_pedido`     DATE,
  `valor`           DECIMAL(14,2) DEFAULT 0,
  `faturado`        DECIMAL(14,2) DEFAULT 0,
  `saldo`           DECIMAL(14,2) DEFAULT 0,
  `total_faturado`  DECIMAL(14,2) DEFAULT 0,
  `comissao_pct`    DECIMAL(6,4) DEFAULT 0,
  `valor_comissao`  DECIMAL(14,2) DEFAULT 0,
  `empresa`         VARCHAR(100),
  `faturado_status` VARCHAR(10),
  `faturamento`     DATE,
  `parcelas`        INT DEFAULT 0,
  {month_cols_def}
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
""".strip()

    month_cols_kpi_def = ',\n  '.join(
        f'`{col}` DECIMAL(12,2) DEFAULT 0' for col in MONTH_SQL_COLS.values()
    )
    create_kpis_mysql = f"""
CREATE TABLE IF NOT EXISTS `meta_kpis` (
  `id`              INT PRIMARY KEY DEFAULT 1,
  `total_vendido`   DECIMAL(16,2) DEFAULT 0,
  `total_faturado`  DECIMAL(16,2) DEFAULT 0,
  `saldo_receber`   DECIMAL(16,2) DEFAULT 0,
  `total_comissao`  DECIMAL(16,2) DEFAULT 0,
  {month_cols_kpi_def}
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
""".strip()

    lines = [
        '-- Dashboard WBL PRIME — dump MySQL gerado automaticamente',
        f'-- Gerado em: {datetime.now().strftime("%d/%m/%Y %H:%M")}',
        '-- Importar: mysql -u usuario -p nome_banco < comissoes_mysql.sql',
        '',
        'SET NAMES utf8mb4;',
        'SET time_zone = "+00:00";',
        '',
        create_comissoes_mysql,
        '',
        create_kpis_mysql,
        '',
        'TRUNCATE TABLE `comissoes`;',
        'TRUNCATE TABLE `meta_kpis`;',
        '',
    ]

    # INSERT comissoes em lotes de 50
    month_cols = list(MONTH_SQL_COLS.values())
    col_list = (
        '`cliente`,`data_pedido`,`valor`,`faturado`,`saldo`,`total_faturado`,'
        '`comissao_pct`,`valor_comissao`,`empresa`,`faturado_status`,`faturamento`,`parcelas`,'
        + ','.join(f'`{c}`' for c in month_cols)
    )

    df = data['df']
    batch, batch_size = [], 50
    for _, rec in df.iterrows():
        pct = rec['comissao_pct'] / 100.0
        vals = [
            _escape_sql(rec['cliente']),
            _escape_sql(_fmt_date(rec['data_pedido'])) if _fmt_date(rec['data_pedido']) else 'NULL',
            rec['valor'], rec['faturado'], rec['saldo'], rec['total_faturado'],
            pct, rec['valor_comissao'],
            _escape_sql(rec['empresa']),
            _escape_sql(rec['faturado_status']) if rec['faturado_status'] else 'NULL',
            _escape_sql(_fmt_date(rec['faturamento'])) if _fmt_date(rec['faturamento']) else 'NULL',
            int(rec['parcelas']) if isinstance(rec['parcelas'], (int, float)) and rec['parcelas'] else 0,
            *[round(float(rec.get(m, 0) or 0), 2) for m in MONTHS],
        ]
        batch.append(f'  ({", ".join(str(v) for v in vals)})')
        if len(batch) >= batch_size:
            lines.append(f'INSERT INTO `comissoes` ({col_list}) VALUES')
            lines.append(',\n'.join(batch) + ';')
            lines.append('')
            batch = []

    if batch:
        lines.append(f'INSERT INTO `comissoes` ({col_list}) VALUES')
        lines.append(',\n'.join(batch) + ';')
        lines.append('')

    # INSERT meta_kpis
    kpis = data['kpis']
    mt   = data['monthly_totals']
    kpi_col_list = (
        '`id`,`total_vendido`,`total_faturado`,`saldo_receber`,`total_comissao`,'
        + ','.join(f'`{c}`' for c in month_cols)
    )
    kpi_vals_str = ', '.join([
        '1',
        str(round(kpis['total_vendido'], 2)),
        str(round(kpis['total_faturado'], 2)),
        str(round(kpis['saldo_receber'], 2)),
        str(round(kpis['total_comissao'], 2)),
        *[str(round(float(mt.get(m, 0)), 2)) for m in MONTHS],
    ])
    lines.append(f'INSERT INTO `meta_kpis` ({kpi_col_list}) VALUES ({kpi_vals_str});')
    lines.append('')

    with open(MYSQL_DUMP, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))


# ── Main ───────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description='Converte Excel de comissões para SQLite e MySQL.')
    parser.add_argument('--excel', default=None, help='Caminho do arquivo Excel')
    parser.add_argument('--sheet', default=None, help='Nome da aba (padrão: Planilha1)')
    args = parser.parse_args()

    cfg       = load_config()
    excel_path = args.excel or cfg['excel'].get('path', EXCEL_PATH)
    sheet_name = args.sheet or cfg['excel'].get('sheet', SHEET_NAME)

    print('=' * 60)
    print('  Dashboard WBL PRIME - Conversor Excel para SQL')
    print('=' * 60)
    print(f'\nArquivo Excel : {excel_path}')
    print(f'Aba           : {sheet_name}')
    print('\nCarregando dados...')

    try:
        data = _load_from_excel(excel_path, sheet_name)
    except FileNotFoundError as e:
        print(f'\n❌ ERRO: {e}')
        sys.exit(1)

    total = len(data['df'])
    print(f'✔  {total} registros carregados ({len(data["df_juratoys"])} JURATOYS, {len(data["df_maped"])} MAPED)')
    print(f'   Total Vendido  : R$ {data["kpis"]["total_vendido"]:,.2f}'.replace(',','X').replace('.', ',').replace('X','.'))
    print(f'   Total Comissão : R$ {data["kpis"]["total_comissao"]:,.2f}'.replace(',','X').replace('.', ',').replace('X','.'))

    print('\nCriando banco SQLite...')
    criar_sqlite(data)
    print(f'✔  {SQLITE_PATH}')

    print('\nGerando dump MySQL...')
    gerar_mysql_dump(data)
    print(f'✔  {MYSQL_DUMP}')

    # Atualiza config.json para usar SQLite automaticamente
    cfg['source'] = 'sqlite'
    cfg.setdefault('sqlite', {})['path'] = SQLITE_PATH
    save_config(cfg)
    print('\n✔  config.json atualizado para usar SQLite')

    print('\n' + '=' * 60)
    print('  CONCLUÍDO!')
    print('=' * 60)
    print('\n📌 Próximos passos:')
    print('   1. Abra o dashboard — já está usando o banco SQLite')
    print('   2. Para MySQL: importe comissoes_mysql.sql no seu servidor')
    print('      mysql -u usuario -p nome_banco < comissoes_mysql.sql')
    print('   3. No dashboard, vá em ⚙️ Fonte de Dados → MySQL e configure')
    print()
    input('Pressione Enter para fechar...')


if __name__ == '__main__':
    main()
