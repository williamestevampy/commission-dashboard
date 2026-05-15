# connectors/sqlite.py
import os
import sqlite3
import pandas as pd
from connectors.base import BaseConnector, _period_to_sql


class SQLiteConnector(BaseConnector):

    def test_connection(self) -> str:
        path = self.config.get('path', '')
        if not os.path.exists(path):
            return f'Banco SQLite não encontrado: {path}'
        try:
            conn = sqlite3.connect(path)
            conn.close()
            return ''
        except Exception as e:
            return str(e)

    def load(self) -> pd.DataFrame:
        path = self.config.get('path', '')
        if not os.path.exists(path):
            raise FileNotFoundError(f'Banco SQLite não encontrado: {path}\nExecute: py excel_para_banco.py')

        periods = self.schema.get('period_columns', [])
        companies = self.schema.get('companies', ['JURATOYS', 'MAPED'])
        conn = sqlite3.connect(path)
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        cur.execute('SELECT * FROM comissoes')
        rows = [dict(r) for r in cur.fetchall()]
        conn.close()

        records = []
        for row in rows:
            empresa = str(row.get('empresa', '') or '')
            if empresa not in companies:
                continue
            valor = float(row.get('valor', 0) or 0)
            if valor == 0:
                continue
            raw_pct = float(row.get('comissao_pct', 0) or 0)
            comissao_pct = round(raw_pct * 100) if raw_pct <= 1.0 else int(raw_pct)
            rec = {
                'cliente': str(row.get('cliente', '') or '').strip(),
                'data_pedido': row.get('data_pedido'),
                'valor': valor,
                'faturado': float(row.get('faturado', 0) or 0),
                'saldo': float(row.get('saldo', 0) or 0),
                'total_faturado': float(row.get('total_faturado', 0) or 0),
                'comissao_pct': comissao_pct,
                'valor_comissao': float(row.get('valor_comissao', 0) or 0),
                'empresa': empresa,
                'faturado_status': row.get('faturado_status'),
                'faturamento': row.get('faturamento'),
                'parcelas': row.get('parcelas'),
            }
            for period in periods:
                sql_col = _period_to_sql(period)
                rec[period] = float(row.get(sql_col, 0) or 0)
            records.append(rec)

        return pd.DataFrame(records) if records else pd.DataFrame()

    def load_kpis(self, df: pd.DataFrame) -> dict | None:
        path = self.config.get('path', '')
        if not os.path.exists(path):
            return None
        conn = sqlite3.connect(path)
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='meta_kpis'")
        if cur.fetchone() is None:
            conn.close()
            return None
        cur.execute('SELECT * FROM meta_kpis LIMIT 1')
        row = cur.fetchone()
        conn.close()
        if row is None:
            return None
        return {
            'total_vendido': float(row['total_vendido'] or 0),
            'total_faturado': float(row['total_faturado'] or 0),
            'saldo_receber': float(row['saldo_receber'] or 0),
            'total_comissao': float(row['total_comissao'] or 0),
        }

    def load_monthly_totals(self, df: pd.DataFrame) -> dict | None:
        path = self.config.get('path', '')
        periods = self.schema.get('period_columns', [])
        if not os.path.exists(path) or not periods:
            return None
        conn = sqlite3.connect(path)
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='meta_kpis'")
        if cur.fetchone() is None:
            conn.close()
            return None
        cur.execute('SELECT * FROM meta_kpis LIMIT 1')
        row = cur.fetchone()
        conn.close()
        if row is None:
            return None
        result = {}
        for period in periods:
            sql_col = _period_to_sql(period)
            try:
                result[period] = float(row[sql_col] or 0)
            except (IndexError, KeyError):
                result[period] = 0.0
        return result