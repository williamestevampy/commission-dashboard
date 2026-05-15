# connectors/api_rest.py
import pandas as pd
from connectors.base import BaseConnector

_DEP_MSG = 'requests não instalado. Execute: py -m pip install requests'


class APIRESTConnector(BaseConnector):

    def _get_requests(self):
        try:
            import requests
            return requests
        except ImportError:
            raise ImportError(_DEP_MSG)

    def test_connection(self) -> str:
        try:
            requests = self._get_requests()
        except ImportError:
            return _DEP_MSG
        url = self.config.get('url', '')
        if not url:
            return 'URL da API não configurada.'
        try:
            r = requests.request(
                method=self.config.get('method', 'GET'),
                url=url,
                headers=self.config.get('headers', {}),
                timeout=5,
            )
            if r.status_code >= 400:
                return f'HTTP {r.status_code}: {r.text[:200]}'
            return ''
        except Exception as e:
            return str(e)

    def load(self) -> pd.DataFrame:
        requests = self._get_requests()
        url = self.config.get('url', '')
        if not url:
            raise ValueError('URL da API não configurada em config.json.')

        r = requests.request(
            method=self.config.get('method', 'GET'),
            url=url,
            headers=self.config.get('headers', {}),
            timeout=30,
        )
        r.raise_for_status()

        data = r.json()
        data_path = self.config.get('data_path', '')
        if data_path and isinstance(data, dict):
            for key in data_path.split('.'):
                data = data[key]

        df = pd.DataFrame(data) if data else pd.DataFrame()
        if df.empty:
            return df

        companies = self.schema.get('companies', ['JURATOYS', 'MAPED'])
        company_col = self.schema.get('company_column', 'empresa')
        value_col = self.schema.get('value_column', 'valor')

        if company_col in df.columns:
            df = df[df[company_col].isin(companies)].reset_index(drop=True)
        if value_col in df.columns:
            df[value_col] = pd.to_numeric(df[value_col], errors='coerce').fillna(0)
            df = df[df[value_col] > 0].reset_index(drop=True)

        return df