# connectors/csv_connector.py
import os
import pandas as pd
from connectors.base import BaseConnector


class CSVConnector(BaseConnector):

    def test_connection(self) -> str:
        path = self.config.get('path', '')
        if not path:
            return 'Caminho do CSV não configurado.'
        if not os.path.exists(path):
            return f'Arquivo CSV não encontrado: {path}'
        return ''

    def load(self) -> pd.DataFrame:
        path = self.config.get('path', '')
        sep = self.config.get('separator', ',')
        companies = self.schema.get('companies', ['JURATOYS', 'MAPED'])
        company_col = self.schema.get('company_column', 'empresa')
        value_col = self.schema.get('value_column', 'valor')

        if not os.path.exists(path):
            raise FileNotFoundError(f'Arquivo CSV não encontrado: {path}')

        df = pd.read_csv(path, sep=sep)
        if value_col in df.columns:
            df[value_col] = pd.to_numeric(df[value_col], errors='coerce').fillna(0)
        if company_col in df.columns:
            df = df[df[company_col].isin(companies)].reset_index(drop=True)
        if value_col in df.columns:
            df = df[df[value_col] > 0].reset_index(drop=True)
        return df