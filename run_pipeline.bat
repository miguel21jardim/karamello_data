@echo off
REM Ponto de entrada para o Agendador de Tarefas do Windows.
REM Roda o pipeline com o Python do .venv, a partir da pasta do projeto.
cd /d "%~dp0"
".venv\Scripts\python.exe" run_pipeline.py %*
exit /b %ERRORLEVEL%
