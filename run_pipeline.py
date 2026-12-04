"""Orquestra a rotina completa do pipeline Karamello.

Executa, em ordem (falha em extract/transform interrompe; gold, relatorio, estoque e pdf rodam
independentemente um do outro):
    1. extract.py tudo        (Microvix -> data/raw)
    2. transform.py           (raw -> data/curated)
    3. gold.py                (curated -> data/gold/*.xlsx)
    4. relatorio_excel.py     (curated -> saidas/relatorio_karamello_AAAA-MM-DD.xlsx)
    5. estoque_historico.py   (raw/curated -> saldo diário, validação e ciclo de vida em data/gold)
    6. proposta_transferencia.py (proposta de transferência entre lojas, Excel + PDF)
    7. comparativo_diario.py  (vendas dia a dia x ano anterior, até ontem -> saidas/comparativo_diario_*.xlsx/.pdf)
    8. pdf_relatorios.py      (data/gold/*.xlsx -> data/gold/pdf/*.pdf; opcional, ver relatorios_pdf.yaml)

Uso:
    python run_pipeline.py                     # rotina completa
    python run_pipeline.py --a-partir transform  # retoma a partir de uma etapa
    python run_pipeline.py --so gold relatorio   # roda só as etapas indicadas

Cada execução grava um log em logs/pipeline_AAAAMMDD_HHMMSS.log (logs com mais de
DIAS_LOG dias são apagados). Código de saída 0 = sucesso, 1 = alguma etapa falhou,
2 = já havia outra execução em andamento. Pensado para rodar pelo Agendador de Tarefas
do Windows (ver agendar_tarefa.ps1).
"""
import argparse
import datetime as dt
import os
import subprocess
import sys
import time
from pathlib import Path

RAIZ = Path(__file__).resolve().parent
LOGS = RAIZ / "logs"
LOCK = RAIZ / "data" / "pipeline.lock"
DIAS_LOG = 30
LOCK_VELHO_HORAS = 6  # lock mais antigo que isso é considerado abandonado (execução que morreu)

ETAPAS = {
    "extract": ["extract.py", "tudo"],
    "transform": ["transform.py"],
    "gold": ["gold.py"],
    "relatorio": ["relatorio_excel.py"],
    "estoque": ["estoque_historico.py"],
    "transferencias": ["proposta_transferencia.py"],   # proposta de transferência: Loja → Loja e Matriz → Lojas (Excel + 2 PDFs)
    "comparativo": ["comparativo_diario.py"],   # vendas dia a dia x mesmo mês do ano anterior, até ontem (Excel + PDF)
    "pdf": ["pdf_relatorios.py"],   # desligado por padrão (relatorios_pdf.yaml); termina sem fazer nada
}
# Etapas cuja falha interrompe o pipeline. As demais (relatórios) são independentes entre si:
# se uma falhar, a outra ainda roda, e o código de saída final indica a falha.
CRITICAS = {"extract", "transform"}


class Log:
    """Escreve ao mesmo tempo no console e no arquivo de log."""

    def __init__(self, caminho: Path):
        caminho.parent.mkdir(parents=True, exist_ok=True)
        self.caminho = caminho
        self.arq = caminho.open("a", encoding="utf-8")

    def __call__(self, msg: str = "") -> None:
        linha = f"[{dt.datetime.now():%Y-%m-%d %H:%M:%S}] {msg}" if msg else ""
        print(linha, flush=True)
        self.arq.write(linha + "\n")
        self.arq.flush()

    def bruto(self, texto: str) -> None:
        """Saída das etapas, sem carimbo de hora."""
        print(texto, end="", flush=True)
        self.arq.write(texto)
        self.arq.flush()

    def fechar(self) -> None:
        self.arq.close()


def limpar_logs_antigos() -> None:
    limite = time.time() - DIAS_LOG * 86400
    for f in LOGS.glob("pipeline_*.log"):
        if f.stat().st_mtime < limite:
            f.unlink(missing_ok=True)


def pegar_lock(log: Log) -> bool:
    LOCK.parent.mkdir(parents=True, exist_ok=True)
    if LOCK.exists():
        idade_h = (time.time() - LOCK.stat().st_mtime) / 3600
        if idade_h < LOCK_VELHO_HORAS:
            log(f"ERRO: já existe uma execução em andamento ({LOCK.read_text(errors='ignore').strip()}). "
                f"Se tiver certeza de que não há, apague {LOCK}.")
            return False
        log(f"Lock abandonado de {idade_h:.1f}h encontrado; seguindo mesmo assim.")
    LOCK.write_text(f"pid {os.getpid()} desde {dt.datetime.now():%Y-%m-%d %H:%M:%S}")
    return True


def rodar_etapa(nome: str, log: Log) -> bool:
    cmd = [sys.executable, "-u", *ETAPAS[nome]]
    env = {**os.environ, "PYTHONUTF8": "1", "PYTHONIOENCODING": "utf-8"}
    log(f"==> {nome}: {' '.join(ETAPAS[nome])}")
    inicio = time.monotonic()
    proc = subprocess.Popen(cmd, cwd=RAIZ, env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                            text=True, encoding="utf-8", errors="replace")
    arquivo_travado = False
    for linha in proc.stdout:
        log.bruto(linha)
        arquivo_travado |= "PermissionError" in linha
    rc = proc.wait()
    duracao = time.monotonic() - inicio
    if rc == 0:
        log(f"<== {nome} OK em {duracao:.0f}s")
        return True
    log(f"<== {nome} FALHOU (código {rc}) após {duracao:.0f}s")
    if arquivo_travado:
        log("    Dica: PermissionError costuma ser planilha de saída aberta no Excel. Feche e rode de novo "
            f"com: run_pipeline.bat --so {nome}")
    return False


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    grupo = ap.add_mutually_exclusive_group()
    grupo.add_argument("--a-partir", choices=ETAPAS, help="começa nesta etapa e segue até o fim")
    grupo.add_argument("--so", nargs="+", choices=ETAPAS, help="roda apenas estas etapas (na ordem padrão)")
    args = ap.parse_args()

    nomes = list(ETAPAS)
    if args.a_partir:
        nomes = nomes[nomes.index(args.a_partir):]
    elif args.so:
        nomes = [n for n in nomes if n in args.so]

    log = Log(LOGS / f"pipeline_{dt.datetime.now():%Y%m%d_%H%M%S}.log")
    try:
        limpar_logs_antigos()
        log(f"Pipeline Karamello - etapas: {', '.join(nomes)}")
        log(f"Python: {sys.executable}")
        if not pegar_lock(log):
            return 2
        try:
            inicio = time.monotonic()
            falhas = []
            for nome in nomes:
                if not rodar_etapa(nome, log):
                    falhas.append(nome)
                    if nome in CRITICAS:
                        log(f"PIPELINE INTERROMPIDO na etapa '{nome}'. Log: {log.caminho}")
                        return 1
            minutos = (time.monotonic() - inicio) / 60
            if falhas:
                log(f"PIPELINE CONCLUÍDO COM FALHAS ({', '.join(falhas)}) em {minutos:.1f} min. Log: {log.caminho}")
                return 1
            log(f"PIPELINE CONCLUÍDO em {minutos:.1f} min")
            return 0
        finally:
            LOCK.unlink(missing_ok=True)
    except Exception as e:  # erro do próprio orquestrador
        log(f"ERRO inesperado no orquestrador: {e!r}")
        return 1
    finally:
        log.fechar()


if __name__ == "__main__":
    sys.exit(main())
