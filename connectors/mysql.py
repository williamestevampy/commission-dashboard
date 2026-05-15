# connectors/mysql.py
import pandas as pd
from connectors.base import BaseConnector, _period_to_sql

_DEP_MSG = 'mysql-connector-python não instalado. Execute: py -m pip install mysql-connector-python'


class MySQLConnector(BaseConnector):

    def _get_conn(self):
        try:
            import mysql.connector
        except ImportError:
            raise ImportError(_DEP_MSG)
        return mysql.connector.connect(
            host=self.config['host'],
            port=int(self.config.get('port', 3306)),
            database=self.config['database'],
            user=self.config['user'],
            password=self.config['password'],
            connection_timeout=5,
        )

    def test_connection(self) -> str:
        try:
            conn = self._get_conn()
            conn.close()
            return ''
        except ImportError:
            return _DEP_MSG
        except Exception as e:
            return str(e)

    def load(self) -> pd.DataFrame:
        conn = self._get_conn()
        cursor = conn.cursor(dictionary=True)
        cursor.execute(self.config.get('query', 'SELECT * FROM comissoes'))
        rows = cursor.fetchall()
        cursor.close()
        conn.close()

        periods = self.schema.get('period_columns', [])
        companies = self.schema.get('companies', ['JURATOYS', 'MAPED'])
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