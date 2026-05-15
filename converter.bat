@echo off
chcp 65001 > nul
echo ============================================================
echo   Dashboard WBL PRIME - Conversor Excel para Banco de Dados
echo ============================================================
echo.
echo Este script vai:
echo   1. Ler o arquivo Excel configurado
echo   2. Criar banco_comissoes.db (SQLite - uso imediato)
echo   3. Gerar comissoes_mysql.sql (importar no MySQL quando tiver)
echo   4. Configurar o dashboard para usar o banco automaticamente
echo.
py excel_para_banco.py %*
