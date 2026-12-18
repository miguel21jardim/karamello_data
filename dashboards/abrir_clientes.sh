#!/usr/bin/env bash
# Abre o dashboard de clientes (CRM) no navegador (http://localhost:8502). Equivalente Linux do abrir_clientes.bat.
# Deixe o terminal aberto enquanto usa o dashboard; Ctrl+C (ou fechar o terminal) encerra.
set -euo pipefail

cd "$(dirname "$(readlink -f "$0")")/.."

if [ ! -x .venv/bin/python ]; then
    echo "Ambiente virtual não encontrado em $(pwd)/.venv"
    echo "Crie com: python3 -m venv .venv && .venv/bin/pip install -r requirements.txt"
    exit 1
fi

exec .venv/bin/python -m streamlit run dashboards/clientes/app.py --server.port 8502 \
    --server.headless false --browser.gatherUsageStats false "$@"
