# connectors/google_sheets.py
import os
import pandas as pd
from connectors.base import BaseConnector

_DEP_MSG = (
    'gspread ou google-auth não instalados. '
    'Execute: py -m pip install gspread google-auth'
)


class GoogleSheetsConnector(BaseConnector):

    def _get_client(self):
        try:
            import gspread
            from google.oauth2.service_account import Credentials
        except ImportError:
            raise ImportError(_DEP_MSG)
        creds_file = self.config.get('credentials_file', 'credentials.json')
        if not os.path.exists(creds_file):
            raise FileNotFoundError(
                f'Arquivo de credenciais não encontrado: {creds_file}\n'
                'Baixe o JSON de credenciais da Google Cloud Console e coloque na pasta do projeto.'
            )
        scopes = ['https://spreadsheets.google.com/feeds', 'https://www.googleapis.com/auth/drive']
        creds = Credentials.from_service_account_file(creds_file, scopes=scopes)
        return gspread.authorize(creds)

    def test_connection(self) -> str:
        try:
            client = self._get_client()
            spreadsheet_id = self.config.get('spreadsheet_id', '')
            client.open_by_key(spreadsheet_id)
            return ''
        except ImportError:
            return _DEP_MSG
        except Exception as e:
            return str(e)

    def load(self) -> pd.DataFrame:
        client = self._get_client()
        spreadsheet_id = self.config.get('spreadsheet_id', '')
        sheet_name = self.config.get('sheet_name', 'Planilha1')

        spreadsheet = client.open_by_key(spreadsheet_id)
        worksheet = spreadsheet.worksheet(sheet_name)
        records = worksheet.get_all_records()

        if not records:
            return pd.DataFrame()

        df = pd.DataFrame(records)
        companies = self.schema.get('companies', ['JURATOYS', 'MAPED'])
        company_col = self.schema.get('company_column', 'empresa')
        value_col = self.schema.get('value_column', 'valor')

        if company_col in df.columns:
            df = df[df[company_col].isin(companies)].reset_index(drop=True)
        if value_col in df.columns:
            df[value_col] = pd.to_numeric(df[value_col], errors='coerce').fillna(0)
            df = df[df[value_col] > 0].reset_index(drop=True)

        return df