@echo off
chcp 65001 > nul
if not exist dashboard.py (
    echo ERRO: dashboard.py nao encontrado.
    echo Execute este arquivo somente apos a instalacao completa.
    pause
    exit /b 1
)
py -m streamlit run dashboard.py
pause
