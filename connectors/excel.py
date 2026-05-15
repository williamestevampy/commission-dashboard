# connectors/excel.py
import openpyxl
import pandas as pd
from connectors.base import BaseConnector


class _Col:
    CLIENTE = 0
    DATA = 1
    VALOR = 2
    FATURADO = 3
    SALDO = 4
    TOTAL_FAT = 6
    COM_PCT = 7
    COM_VAL = 8
    EMPRESA = 9
    FAT_STATUS = 10
    FATURAMENTO = 11
    PARCELAS = 12
    MONTH_START = 13


class ExcelConnector(BaseConnector):
    def __init__(self, config: dict, schema: dict):
        super().__init__(config, schema)
        self._rows_cache: list | None = None

    def _read_rows(self) -> list:
        if self._rows_cache is None:
            path = self.config.get('path', '')
            sheet = self.config.get('sheet', 'Planilha1')
            try:
                wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            except FileNotFoundError:
                raise FileNotFoundError(f'Arquivo Excel não encontrado: {path}')
            if sheet not in wb.sheetnames:
                wb.close()
                raise ValueError(f"Aba '{sheet}' não encontrada.")
            ws = wb[sheet]
            self._rows_cache = [
                r for r in ws.iter_rows(values_only=True) if any(v is not None for v in r)
            ]
            wb.close()
        return self._rows_cache

    def test_connection(self) -> str:
        try:
            self._rows_cache = None
            self._read_rows()
            return ''
        except Exception as e:
            return str(e)

    def load(self) -> pd.DataFrame:
        all_rows = self._read_rows()
        periods = self.schema.get('period_columns', [])
        companies = tuple(self.schema.get('companies', ('JURATOYS', 'MAPED')))
        data_rows = all_rows[1:]

        records = []
        for r in data_rows:
            if r[_Col.EMPRESA] not in companies:
                continue
            if not isinstance(r[_Col.VALOR], (int, float)):
                continue
            rec = {
                'cliente': (r[_Col.CLIENTE] or '').strip(),
                'data_pedido': r[_Col.DATA],
                'valor': float(r[_Col.VALOR] or 0),
                'faturado': float(r[_Col.FATURADO] or 0),
                'saldo': float(r[_Col.SALDO] or 0),
                'total_faturado': float(r[_Col.TOTAL_FAT] or 0),
                'comissao_pct': round(float(r[_Col.COM_PCT] or 0) * 100),
                'valor_comissao': float(r[_Col.COM_VAL] or 0),
                'empresa': r[_Col.EMPRESA],
                'faturado_status': r[_Col.FAT_STATUS],
                'faturamento': r[_Col.FATURAMENTO],
                'parcelas': r[_Col.PARCELAS],
            }
            for i, period in enumerate(periods):
                idx = _Col.MONTH_START + i
                rec[period] = float(r[idx] or 0) if idx < len(r) else 0.0
            records.append(rec)

        return pd.DataFrame(records) if records else pd.DataFrame()

    def load_kpis(self, df: pd.DataFrame) -> dict | None:
        all_rows = self._read_rows()
        total_row = next((r for r in all_rows[1:] if r[_Col.CLIENTE] == 'TOTAL'), None)
        if total_row is None:
            return None
        return {
            'total_vendido': float(total_row[_Col.VALOR] or 0),
            'total_faturado': float(total_row[_Col.TOTAL_FAT] or 0),
            'saldo_receber': float(total_row[_Col.SALDO] or 0),
            'total_comissao': float(total_row[_Col.COM_VAL] or 0),
        }

    def load_monthly_totals(self, df: pd.DataFrame) -> dict | None:
        all_rows = self._read_rows()
        periods = self.schema.get('period_columns', [])
        total_row = next((r for r in all_rows[1:] if r[_Col.CLIENTE] == 'TOTAL'), None)
        if total_row is None:
            return None
        return {
            periods[i]: float(total_row[_Col.MONTH_START + i] or 0)
            for i in range(len(periods))
            if _Col.MONTH_START + i < len(total_row)
        }