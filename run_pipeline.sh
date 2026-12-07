#!/usr/bin/env bash
# Ponto de entrada do pipeline no Linux (cron/terminal). Equivalente do run_pipeline.bat.
# Roda o run_pipeline.py com o Python do .venv, a partir da pasta do projeto, de onde quer que seja chamado.
# Argumentos vão para o run_pipeline.py, ex.: ./run_pipeline.sh --so comparativo pdf
# Código de saída: o do run_pipeline.py (0 ok, 1 falha, 2 já estava rodando, 3 concluído com alertas).
set -euo pipefail

cd "$(dirname "$(readlink -f "$0")")"

if [ ! -x .venv/bin/python ]; then
    echo "ERRO: ambiente virtual não encontrado em $(pwd)/.venv" >&2
    echo "Crie com: python3 -m venv .venv && .venv/bin/pip install -r requirements.txt" >&2
    exit 1
fi

exec .venv/bin/python run_pipeline.py "$@"
