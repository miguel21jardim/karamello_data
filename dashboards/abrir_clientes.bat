@echo off
REM Abre o dashboard de clientes (CRM) no navegador (http://localhost:8502).
REM Deixe esta janela aberta enquanto usa o dashboard; feche-a para encerrar.
cd /d "%~dp0.."
".venv\Scripts\python.exe" -m streamlit run dashboards\clientes\app.py --server.port 8502 --server.headless false --browser.gatherUsageStats false
pause
