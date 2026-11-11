@echo off
REM Abre o dashboard de produtos no navegador (http://localhost:8501).
REM Deixe esta janela aberta enquanto usa o dashboard; feche-a para encerrar.
cd /d "%~dp0.."
".venv\Scripts\python.exe" -m streamlit run dashboards\app.py --server.headless false --browser.gatherUsageStats false
pause
