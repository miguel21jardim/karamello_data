"""Orquestra a rotina completa do pipeline Karamello.

Etapas, na ordem (entre parênteses, de quem cada uma depende):
    1. extract         extract.py tudo               Microvix -> data/raw                      [crítica]
    2. transform       transform.py                  raw -> data/curated          (extract)    [crítica]
    3. gold            gold.py                       6 relatórios de estoque      (transform)
    4. estoque_colecao estoque_loja_colecao.py       estoque por loja x coleção   (transform)
    5. relatorio       relatorio_excel.py            relatório Karamello          (transform)
    6. estoque         estoque_historico.py          saldo diário, validação, ciclo de vida (transform)
    7. transferencias  proposta_transferencia.py     proposta Loja → Loja e Matriz → Lojas (transform, estoque)
    8. comparativo     comparativo_diario.py         vendas dia a dia x ano anterior (transform)
    9. vendedoras      performance_vendedoras.py     performance de vendedoras (transform)
   10. pdf             pdf_relatorios.py             PDF do ranking (geral e por loja), da cobertura e do estoque por coleção (gold)
   11. limpeza         limpar_saidas.py              apaga saídas com data e logs antigos (retencao.yaml)
Todas as saídas ficam em data/gold/<relatório>/.

Regras:
    - Falha numa etapa crítica interrompe o pipeline (só a limpeza ainda roda).
    - Uma etapa cuja dependência falhou é PULADA (não roda sobre os dados de ontem).
    - Status de cada etapa: OK (código 0) · ALERTA (código 3: terminou com ressalva, ex. PDF não gerado,
      acurácia baixa, critério de aceite) · FALHA (outro código ou tempo esgotado) · PULADA.
    - Antes de começar, confere config.yaml, bibliotecas e LibreOffice. Sem LibreOffice, os PDFs são
      desligados (--sem-pdf automático) e as etapas que os geram terminam em ALERTA.

Uso:
    python run_pipeline.py                         # rotina completa
    python run_pipeline.py --a-partir transform    # retoma a partir de uma etapa
    python run_pipeline.py --so gold relatorio     # só as etapas indicadas (dependências fora da lista
                                                   # contam como atendidas)
    python run_pipeline.py --sem-pdf               # não gera PDFs
    python run_pipeline.py --colecao "VERAO 26"    # força a coleção no gold e no estoque
    python run_pipeline.py --detalhe               # etapas com as tabelas de diagnóstico
    python run_pipeline.py --dry-run               # mostra o que rodaria, sem rodar

Logs: logs/pipeline_AAAAMMDD_HHMMSS.log (enxuto: o que cada etapa gravou, avisos e o resumo final) e
logs/detalhe/pipeline_AAAAMMDD_HHMMSS_detalhe.log (saída completa, com tracebacks). A limpeza apaga os antigos.
Código de saída: 0 sucesso · 1 alguma etapa falhou · 2 já havia outra execução em andamento ·
3 concluído com alertas. Pensado para o Agendador de Tarefas do Windows (ver agendar_tarefa.ps1).
"""
import argparse
import datetime as dt
import importlib.util
import json
import os
import subprocess
import sys
import threading
import time
from dataclasses import dataclass, field
from pathlib import Path

RAIZ = Path(__file__).resolve().parent
LOGS = RAIZ / "logs"
LOCK = RAIZ / "data" / "pipeline.lock"
LOCK_VELHO_HORAS = 6       # lock mais velho que isso é abandonado, mesmo que o PID exista (PID reutilizado)
LINHAS_ERRO = 15           # linhas finais da saída de uma etapa que falhou, repetidas no log principal
BIBLIOTECAS = ["pandas", "duckdb", "openpyxl", "yaml", "requests", "pyarrow"]

OK, ALERTA, FALHA, PULADA = "OK", "ALERTA", "FALHA", "PULADA"
CODIGO_ALERTA = 3


@dataclass(frozen=True)
class Etapa:
    nome: str
    script: str
    args: tuple = ()
    depende_de: tuple = ()
    critica: bool = False
    timeout_min: int = 30
    gera_pdf: bool = False          # aceita --sem-pdf (o Excel sai mesmo sem PDF)
    so_pdf: bool = False            # a etapa só gera PDF: sem PDF, é pulada
    aceita_colecao: bool = False    # aceita --colecao
    sempre: bool = False            # roda mesmo depois de uma falha crítica


ETAPAS = [
    Etapa("extract", "extract.py", ("tudo",), critica=True, timeout_min=60),
    Etapa("transform", "transform.py", depende_de=("extract",), critica=True, timeout_min=15),
    Etapa("gold", "gold.py", depende_de=("transform",), aceita_colecao=True, timeout_min=15),
    Etapa("estoque_colecao", "estoque_loja_colecao.py", depende_de=("transform",), timeout_min=10),
    Etapa("relatorio", "relatorio_excel.py", depende_de=("transform",), timeout_min=15),
    Etapa("estoque", "estoque_historico.py", depende_de=("transform",), aceita_colecao=True),
    Etapa("transferencias", "proposta_transferencia.py", depende_de=("transform", "estoque"), gera_pdf=True),
    Etapa("comparativo", "comparativo_diario.py", depende_de=("transform",), gera_pdf=True, timeout_min=15),
    Etapa("vendedoras", "performance_vendedoras.py", depende_de=("transform",), timeout_min=15),
    Etapa("pdf", "pdf_relatorios.py", depende_de=("gold",), so_pdf=True, timeout_min=15),
    Etapa("limpeza", "limpar_saidas.py", sempre=True, timeout_min=5),
]
NOMES = [e.nome for e in ETAPAS]


@dataclass
class Resultado:
    etapa: str
    status: str
    duracao: float = 0.0
    obs: str = ""


@dataclass
class Opcoes:
    sem_pdf: bool = False
    motivo_sem_pdf: str = ""
    colecao: str | None = None
    detalhe: bool = False
    avisos: list = field(default_factory=list)


# ---------------------------------------------------------------------
# Log: principal (enxuto) + detalhe (tudo)
# ---------------------------------------------------------------------
class Log:
    """Log principal no console e em arquivo; log de detalhe só em arquivo, com a saída completa."""

    def __init__(self, principal: Path, detalhe: Path):
        principal.parent.mkdir(parents=True, exist_ok=True)
        detalhe.parent.mkdir(parents=True, exist_ok=True)
        self.caminho, self.caminho_detalhe = principal, detalhe
        self.arq = principal.open("a", encoding="utf-8")
        self.det = detalhe.open("a", encoding="utf-8")

    def __call__(self, msg: str = "") -> None:
        """Linha do orquestrador, com hora (vai para os dois logs)."""
        linha = f"[{dt.datetime.now():%Y-%m-%d %H:%M:%S}] {msg}" if msg else ""
        self._principal(linha)
        self._detalhe(linha)

    def etapa(self, linha: str, no_principal: bool = True) -> None:
        """Linha de saída de uma etapa (sem hora). Sempre no detalhe; no principal, se pedido."""
        linha = linha.rstrip("\n")
        self._detalhe(linha)
        if no_principal:
            self._principal(f"    {linha}" if linha else "")

    def _principal(self, linha: str) -> None:
        print(linha, flush=True)
        self.arq.write(linha + "\n")
        self.arq.flush()

    def _detalhe(self, linha: str) -> None:
        self.det.write(linha + "\n")
        self.det.flush()

    def fechar(self) -> None:
        self.arq.close()
        self.det.close()


class FiltroTraceback:
    """Tira os tracebacks do log principal, deixando só a linha final da exceção (o resto fica no detalhe)."""

    def __init__(self):
        self.dentro = False
        self.excecao = ""                # última linha de exceção vista (ErroX: mensagem)

    def mostrar(self, linha: str) -> bool:
        if linha.startswith("Traceback (most recent call last)"):
            self.dentro = True
            return False
        if self.dentro:
            if linha.startswith((" ", "\t")) or not linha.strip():
                return False
            self.dentro = False
            self.excecao = linha.strip()
        if linha.startswith(("During handling of the above exception", "The above exception was")):
            return False
        return True


# ---------------------------------------------------------------------
# Trava (uma execução por vez)
# ---------------------------------------------------------------------
def pid_vivo(pid: int) -> bool:
    if pid <= 0:
        return False
    if os.name == "nt":
        import ctypes
        k32 = ctypes.windll.kernel32
        h = k32.OpenProcess(0x1000, False, pid)        # PROCESS_QUERY_LIMITED_INFORMATION
        if not h:
            return False
        codigo = ctypes.c_ulong()
        try:
            return bool(k32.GetExitCodeProcess(h, ctypes.byref(codigo))) and codigo.value == 259  # STILL_ACTIVE
        finally:
            k32.CloseHandle(h)
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    return True


def pegar_lock(log: Log, lock: Path = LOCK) -> bool:
    """Cria o lock de forma atômica. Lock de processo morto ou muito velho é tratado como abandonado."""
    lock.parent.mkdir(parents=True, exist_ok=True)
    for _ in range(2):
        try:
            fd = os.open(lock, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        except FileExistsError:
            try:
                info = json.loads(lock.read_text(encoding="utf-8"))
                pid = int(info.get("pid", 0))
            except (OSError, ValueError, TypeError):
                info, pid = {}, 0                       # lock antigo (texto) ou corrompido
            try:
                idade_h = (time.time() - lock.stat().st_mtime) / 3600
            except FileNotFoundError:
                continue                                # o outro terminou agora: tenta de novo
            if pid_vivo(pid) and idade_h < LOCK_VELHO_HORAS:
                log(f"ERRO: já existe uma execução em andamento (pid {pid} desde {info.get('inicio', '?')}). "
                    f"Se tiver certeza de que não há, apague {lock}.")
                return False
            motivo = f"pid {pid} não está mais rodando" if not pid_vivo(pid) else f"tem {idade_h:.1f}h"
            log(f"Lock abandonado encontrado ({motivo}); seguindo.")
            lock.unlink(missing_ok=True)
            continue
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump({"pid": os.getpid(), "inicio": f"{dt.datetime.now():%Y-%m-%d %H:%M:%S}"}, f)
        return True
    log(f"ERRO: não consegui criar o lock {lock}.")
    return False


# ---------------------------------------------------------------------
# Pré-requisitos
# ---------------------------------------------------------------------
def verificar_ambiente(etapas: list[Etapa], opcoes: Opcoes, raiz: Path = RAIZ) -> list[str]:
    """Erros que impedem de começar. Também liga o --sem-pdf sozinho se não houver LibreOffice."""
    erros = []
    faltando = [b for b in BIBLIOTECAS if importlib.util.find_spec(b) is None]
    if faltando:
        erros.append(f"bibliotecas não instaladas no Python {sys.executable}: {', '.join(faltando)} "
                     "(rode: .venv\\Scripts\\pip install -r requirements.txt)")
    nomes = {e.nome for e in etapas}
    if "extract" in nomes:
        cfg = raiz / "config.yaml"
        if not cfg.is_file():
            erros.append(f"{cfg.name} não encontrado (copie o config.example.yaml e preencha a chave)")
        elif not faltando:
            import yaml
            dados = yaml.safe_load(cfg.read_text(encoding="utf-8")) or {}
            if not dados.get("chave") or dados.get("chave") == "SUA-CHAVE-AQUI":
                erros.append(f"{cfg.name}: chave da API do Microvix não preenchida")
    if "transform" not in nomes and any("transform" in e.depende_de for e in etapas):
        if not (raiz / "data" / "curated" / "fato_vendas.parquet").is_file():
            erros.append("data/curated está vazia: rode o transform antes (ou o pipeline completo)")
    precisa_pdf = any(e.gera_pdf or e.so_pdf for e in etapas)
    if precisa_pdf and not opcoes.sem_pdf and not faltando:
        try:
            sys.path.insert(0, str(raiz))
            from pdf_relatorios import ErroPDF, localizar_soffice
            try:
                localizar_soffice()
            except ErroPDF as e:
                opcoes.sem_pdf = True
                opcoes.motivo_sem_pdf = "LibreOffice não encontrado"
                opcoes.avisos.append(f"PDFs desligados nesta execução: {e}")
        except ImportError:
            pass
    return erros


# ---------------------------------------------------------------------
# Execução
# ---------------------------------------------------------------------
def comando(etapa: Etapa, opcoes: Opcoes) -> list[str]:
    cmd = [sys.executable, "-u", etapa.script, *etapa.args]
    if etapa.gera_pdf and opcoes.sem_pdf:
        cmd.append("--sem-pdf")
    if etapa.aceita_colecao and opcoes.colecao:
        cmd += ["--colecao", opcoes.colecao]
    return cmd


def rodar_etapa(etapa: Etapa, opcoes: Opcoes, log: Log, cwd: Path = RAIZ) -> Resultado:
    cmd = comando(etapa, opcoes)
    env = {**os.environ, "PYTHONUTF8": "1", "PYTHONIOENCODING": "utf-8",
           "KARAMELLO_DETALHE": "1" if opcoes.detalhe else "0"}
    log(f"==> {etapa.nome}: {' '.join(cmd[2:])}")
    inicio = time.monotonic()
    proc = subprocess.Popen(cmd, cwd=cwd, env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                            text=True, encoding="utf-8", errors="replace")
    estourou = threading.Event()

    def matar():
        estourou.set()
        proc.kill()

    relogio = threading.Timer(etapa.timeout_min * 60, matar)
    relogio.daemon = True
    relogio.start()
    filtro, ultimas, alertas, avisos, erros = FiltroTraceback(), [], [], 0, []
    arquivo_travado = False
    try:
        for linha in proc.stdout:
            linha = linha.rstrip("\n")
            log.etapa(linha, filtro.mostrar(linha))
            ultimas = (ultimas + [linha])[-LINHAS_ERRO:]
            arquivo_travado |= "PermissionError" in linha
            texto = linha.strip()
            if texto.startswith("ALERTA:"):
                alertas.append(texto[len("ALERTA:"):].strip())
            elif texto.startswith("AVISO:"):
                avisos += 1
            elif texto.startswith("ERRO"):
                erros.append(texto)
        rc = proc.wait()
    finally:
        relogio.cancel()
        proc.stdout.close()
    duracao = time.monotonic() - inicio

    if estourou.is_set():
        status, obs = FALHA, f"tempo esgotado ({etapa.timeout_min} min); processo encerrado"
    elif rc == 0:
        status, obs = OK, f"{avisos} aviso(s)" if avisos else ""
    elif rc == CODIGO_ALERTA:
        status, obs = ALERTA, "; ".join(alertas) or "terminou com alerta (código 3)"
    else:
        status = FALHA
        obs = (filtro.excecao or (erros[-1] if erros else "")
               or next((x.strip() for x in reversed(ultimas) if x.strip()), f"código {rc}"))
    if status == OK and etapa.gera_pdf and opcoes.sem_pdf and opcoes.motivo_sem_pdf:
        status, obs = ALERTA, f"PDF não gerado ({opcoes.motivo_sem_pdf})"

    obs = obs if len(obs) <= 200 else obs[:197] + "..."
    log(f"<== {etapa.nome} {status} em {duracao:.0f}s" + (f" · {obs}" if obs and status != OK else ""))
    if status == FALHA:
        if filtro.excecao:
            log(f"    traceback completo em {log.caminho_detalhe.relative_to(log.caminho_detalhe.parents[2])}")
        if arquivo_travado:
            log("    Dica: PermissionError costuma ser planilha ou PDF de saída aberto. Feche e rode de novo "
                f"com: run_pipeline.bat --so {etapa.nome}")
    return Resultado(etapa.nome, status, duracao, obs)


def selecionar(a_partir: str | None, so: list[str] | None) -> list[Etapa]:
    if a_partir:
        return ETAPAS[NOMES.index(a_partir):]
    if so:
        return [e for e in ETAPAS if e.nome in so]
    return list(ETAPAS)


def executar(etapas: list[Etapa], opcoes: Opcoes, log: Log, cwd: Path = RAIZ) -> list[Resultado]:
    """Roda as etapas na ordem, respeitando dependências e etapas críticas."""
    selecionadas = {e.nome for e in etapas}
    resultados: dict[str, Resultado] = {}
    interrompido = None
    for etapa in etapas:
        if interrompido and not etapa.sempre:
            resultados[etapa.nome] = Resultado(etapa.nome, PULADA, obs=f"pipeline interrompido em '{interrompido}'")
            continue
        falhas = [d for d in etapa.depende_de if d in selecionadas and resultados[d].status in (FALHA, PULADA)]
        if falhas:
            r = Resultado(etapa.nome, PULADA, obs=f"dependência sem sucesso: {', '.join(falhas)}")
        elif etapa.so_pdf and opcoes.sem_pdf:
            motivo = opcoes.motivo_sem_pdf or "--sem-pdf"
            r = Resultado(etapa.nome, ALERTA if opcoes.motivo_sem_pdf else PULADA, obs=f"sem PDF ({motivo})")
        else:
            r = rodar_etapa(etapa, opcoes, log, cwd)
        if r.status == PULADA or (r.status == ALERTA and etapa.so_pdf and opcoes.sem_pdf):
            log(f"--- {etapa.nome} {r.status}: {r.obs}")
        resultados[etapa.nome] = r
        if r.status == FALHA and etapa.critica:
            interrompido = etapa.nome
    return list(resultados.values())


def resumo(resultados: list[Resultado], log: Log, minutos: float) -> int:
    log("")
    log("Resumo:")
    largura = max(len(r.etapa) for r in resultados)
    for r in resultados:
        dur = f"{r.duracao:5.0f}s" if r.status not in (PULADA,) and r.duracao else "     -"
        obs = r.obs if len(r.obs) <= 110 else r.obs[:107] + "..."
        log(f"  {r.etapa:<{largura}}  {r.status:<6}  {dur}  {obs}".rstrip())
    status = {r.status for r in resultados}
    if FALHA in status:
        final, codigo = "CONCLUÍDO COM FALHAS", 1
    elif ALERTA in status:
        final, codigo = "CONCLUÍDO COM ALERTAS", CODIGO_ALERTA
    else:
        final, codigo = "CONCLUÍDO", 0
    if any(r.status == PULADA and "interrompido" in r.obs for r in resultados):
        final = "INTERROMPIDO"
    log(f"Resultado: {final} em {minutos:.1f} min · log: {log.caminho.relative_to(log.caminho.parents[1])}")
    return codigo


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    grupo = ap.add_mutually_exclusive_group()
    grupo.add_argument("--a-partir", choices=NOMES, help="começa nesta etapa e segue até o fim")
    grupo.add_argument("--so", nargs="+", choices=NOMES, help="roda apenas estas etapas (na ordem padrão)")
    ap.add_argument("--sem-pdf", action="store_true", help="não gera PDFs (o Excel sai normalmente)")
    ap.add_argument("--colecao", help="força a coleção no gold e no estoque (texto igual ao desc_colecao)")
    ap.add_argument("--detalhe", action="store_true", help="etapas imprimem as tabelas de diagnóstico")
    ap.add_argument("--dry-run", action="store_true", help="mostra o que rodaria, sem rodar nada")
    args = ap.parse_args(argv)

    etapas = selecionar(args.a_partir, args.so)
    opcoes = Opcoes(sem_pdf=args.sem_pdf, colecao=args.colecao, detalhe=args.detalhe)
    erros = verificar_ambiente(etapas, opcoes)

    if args.dry_run:
        print(f"Python: {sys.executable}")
        for e in etapas:
            deps = f"  (depende de: {', '.join(e.depende_de)})" if e.depende_de else ""
            extra = " [crítica]" if e.critica else ""
            pulo = "  -> seria PULADA (sem PDF)" if e.so_pdf and opcoes.sem_pdf else ""
            print(f"  {e.nome:<15} {' '.join(comando(e, opcoes)[2:])}{deps}{extra}{pulo}")
        for a in opcoes.avisos:
            print(f"AVISO: {a}")
        for e in erros:
            print(f"ERRO: {e}")
        return 1 if erros else 0

    agora = dt.datetime.now()
    log = Log(LOGS / f"pipeline_{agora:%Y%m%d_%H%M%S}.log",
              LOGS / "detalhe" / f"pipeline_{agora:%Y%m%d_%H%M%S}_detalhe.log")
    try:
        log(f"Pipeline Karamello · etapas: {', '.join(e.nome for e in etapas)}")
        if erros:
            for e in erros:
                log(f"ERRO: {e}")
            log("Resultado: NÃO INICIADO (pré-requisitos acima)")
            return 1
        for a in opcoes.avisos:
            log(f"AVISO: {a}")
        if not pegar_lock(log):
            return 2
        try:
            inicio = time.monotonic()
            resultados = executar(etapas, opcoes, log)
            return resumo(resultados, log, (time.monotonic() - inicio) / 60)
        finally:
            LOCK.unlink(missing_ok=True)
    except Exception as e:  # erro do próprio orquestrador
        log(f"ERRO inesperado no orquestrador: {e!r}")
        return 1
    finally:
        log.fechar()


if __name__ == "__main__":
    sys.exit(main())
