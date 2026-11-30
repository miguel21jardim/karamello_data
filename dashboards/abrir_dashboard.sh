#!/usr/bin/env bash
# Abre o dashboard de produtos no navegador (http://localhost:8501). Equivalente Linux do abrir_dashboard.bat.
# Deixe o terminal aberto enquanto usa o dashboard; Ctrl+C (ou fechar o terminal) encerra.
# Argumentos extras vão para o streamlit, ex.: ./abrir_dashboard.sh --server.port 8502
set -euo pipefail

cd "$(dirname "$(readlink -f "$0")")/.."

if [ ! -x .venv/bin/python ]; then
    echo "Ambiente virtual não encontrado em $(pwd)/.venv"
    echo "Crie com: python3 -m venv .venv && .venv/bin/pip install -r requirements.txt"
    exit 1
fi

exec .venv/bin/python -m streamlit run dashboards/app.py \
    --server.headless false --browser.gatherUsageStats false "$@"
