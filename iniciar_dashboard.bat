@echo off
title Visualizador 5 Rubros (2021-2026) - Colombia Compra Eficiente
cd /d "%~dp0"
echo Iniciando Visualizador Streamlit 5 Rubros (ANCP-CCE)...
"C:\Users\USUARIO\.conda\envs\ColombiaCompra\python.exe" -m streamlit run app.py --server.port 8501 --server.headless false --browser.gatherUsageStats false
pause
