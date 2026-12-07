#!/usr/bin/env bash
# Registra (ou atualiza) o pipeline no crontab do seu usuário. Equivalente Linux do agendar_tarefa.ps1.
#
# Uso (na pasta do projeto):
#     ./agendar_tarefa.sh                    # todo dia às 06:00
#     ./agendar_tarefa.sh --horario 05:30
#     ./agendar_tarefa.sh --mostrar          # mostra a linha agendada
#     ./agendar_tarefa.sh --remover
#
# A linha roda run_pipeline.sh com o seu usuário (não precisa de sudo). Diferente do Agendador do Windows,
# o cron não roda depois se o PC estava desligado no horário: rode ./run_pipeline.sh à mão nesse caso.
# Os logs continuam em logs/; a saída do console da última rodada fica em logs/cron_ultima_rodada.log
# (resultado: grep "Resultado" nele, ou o log mais recente em logs/pipeline_*.log).
set -euo pipefail

MARCA="# karamello-pipeline"
HORARIO="06:00"
ACAO="agendar"

while [ $# -gt 0 ]; do
    case "$1" in
        --horario) HORARIO="${2:-}"; shift 2 ;;
        --remover) ACAO="remover"; shift ;;
        --mostrar) ACAO="mostrar"; shift ;;
        -h|--help) sed -n '2,13p' "$0" | sed 's/^# \{0,1\}//'; exit 0 ;;
        *) echo "Argumento desconhecido: $1 (use --help)" >&2; exit 1 ;;
    esac
done

if ! command -v crontab >/dev/null; then
    echo "ERRO: crontab não encontrado. Instale o cron (ex.: sudo apt install cron)." >&2
    exit 1
fi

RAIZ="$(dirname "$(readlink -f "$0")")"
atual="$(crontab -l 2>/dev/null || true)"
sem_a_nossa="$(printf '%s\n' "$atual" | grep -vF "$MARCA" || true)"

case "$ACAO" in
    mostrar)
        linha="$(printf '%s\n' "$atual" | grep -F "$MARCA" || true)"
        if [ -n "$linha" ]; then echo "$linha"; else echo "Nenhum agendamento do pipeline no crontab."; fi
        exit 0 ;;
    remover)
        if ! printf '%s\n' "$atual" | grep -qF "$MARCA"; then
            echo "Nenhum agendamento do pipeline no crontab."; exit 0
        fi
        printf '%s\n' "$sem_a_nossa" | sed '/^$/d' | crontab -
        echo "Agendamento do pipeline removido."
        exit 0 ;;
esac

if ! [[ "$HORARIO" =~ ^([01]?[0-9]|2[0-3]):([0-5][0-9])$ ]]; then
    echo "ERRO: horário inválido '$HORARIO' (use HH:MM, ex.: 05:30)." >&2
    exit 1
fi
hora=$((10#${BASH_REMATCH[1]}))
minuto=$((10#${BASH_REMATCH[2]}))

[ -x "$RAIZ/run_pipeline.sh" ] || { echo "ERRO: não encontrei $RAIZ/run_pipeline.sh executável." >&2; exit 1; }
[ -x "$RAIZ/.venv/bin/python" ] || { echo "ERRO: não encontrei o .venv em $RAIZ." >&2; exit 1; }
mkdir -p "$RAIZ/logs"

# Aspas simples protegem caminhos com espaço; "%" tem significado especial no cron e não aparece aqui.
linha="$minuto $hora * * * '$RAIZ/run_pipeline.sh' > '$RAIZ/logs/cron_ultima_rodada.log' 2>&1 $MARCA"
{ printf '%s\n' "$sem_a_nossa" | sed '/^$/d'; echo "$linha"; } | crontab -

echo "Pipeline agendado para todo dia às $(printf '%02d:%02d' "$hora" "$minuto")."
echo "Rodar agora:   $RAIZ/run_pipeline.sh"
echo "Ver agendado:  $RAIZ/agendar_tarefa.sh --mostrar"
echo "Ver resultado: tail -n 20 $RAIZ/logs/cron_ultima_rodada.log"
echo "  código de saída: 0 = sucesso, 3 = concluído com alertas, 1 = alguma etapa falhou, 2 = já estava rodando"
