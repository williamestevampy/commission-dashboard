# connectors/base.py
from abc import ABC, abstractmethod
import unicodedata
import pandas as pd


def _period_to_sql(period: str) -> str:
    """'MAIO/25' -> 'maio_25', 'MARCO/26' -> 'marco_26'"""
    normalized = unicodedata.normalize('NFKD', period).encode('ascii', 'ignore').decode()
    return normalized.lower().replace('/', '_').replace(' ', '_')


class BaseConnector(ABC):
    def __init__(self, config: dict, schema: dict):
        self.config = config
        self.schema = schema

    @abstractmethod
    def load(self) -> pd.DataFrame:
        """Return DataFrame with columns matching schema column names."""
        ...

    @abstractmethod
    def test_connection(self) -> str:
        """Return '' if OK, error message if failed."""
        ...

    def load_kpis(self, df: pd.DataFrame) -> dict | None:
        """Return pre-computed KPIs if available, None to compute from df."""
        return None

    def load_monthly_totals(self, df: pd.DataFrame) -> dict | None:
        """Return pre-computed monthly totals if available, None to compute from df."""
        return None