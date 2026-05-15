# connectors/__init__.py
from connectors.excel import ExcelConnector
from connectors.sqlite import SQLiteConnector
from connectors.mysql import MySQLConnector
from connectors.postgresql import PostgreSQLConnector
from connectors.csv_connector import CSVConnector
from connectors.google_sheets import GoogleSheetsConnector
from connectors.api_rest import APIRESTConnector

CONNECTOR_MAP = {
    'excel': ExcelConnector,
    'sqlite': SQLiteConnector,
    'mysql': MySQLConnector,
    'postgresql': PostgreSQLConnector,
    'csv': CSVConnector,
    'google_sheets': GoogleSheetsConnector,
    'api_rest': APIRESTConnector,
}