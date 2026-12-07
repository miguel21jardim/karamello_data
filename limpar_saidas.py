"""Limpa as saídas com data no nome em data/gold e os logs antigos, pelas regras de retencao.yaml.

Os relatórios diários (relatorio_karamello_AAAA-MM-DD.xlsx, PDFs do dia etc.) se acumulam a cada rodada.
Este script deixa em cada pasta de relatório só o que importa: o mais recente de cada tipo de arquivo, os
últimos dias configurados e, onde pedido, o fechamento de cada mês. Arquivos de nome fixo, subpastas
(parquet/) e qualquer coisa fora de data/gold e logs/ nunca são tocados.

Uso:
    python limpar_saidas.py --simular    # só mostra o que apagaria
    python limpar_saidas.py              # apaga
    python run_pipeline.py --so limpeza  # o mesmo, pelo orquestrador (roda no fim de toda execução)

Código de saída: 0 ok · 1 erro de configuração · 3 algum arquivo não pôde ser apagado (aberto no Excel ou
num leitor de PDF); os demais foram apagados.
"""
import argparse
import datetime as dt
import re
import sys
from dataclasses import dataclass
from pathlib import Path

import yaml

from caminhos import GOLD, LOGS, RAIZ, relativo
from log_etapa import CODIGO_ALERTA, alerta, erro

CONFIG = RAIZ / "retencao.yaml"

# <tipo>[_AAAA-MM]_AAAA-MM-DD.xlsx|pdf  (o _AAAA-MM opcional é o mês do comparativo diário)
PADRAO_ARQUIVO = re.compile(r"^(?P<tipo>.+?)(?:_\d{4}-\d{2})?_(?P<data>\d{4}-\d{2}-\d{2})\.(?P<ext>xlsx|pdf)$",
                            re.IGNORECASE)
# pipeline_AAAAMMDD_HHMMSS[_detalhe].log
PADRAO_LOG = re.compile(r"^pipeline_(?P<data>\d{8})_\d{6}(?:_detalhe)?\.log$")

PADRAO_REGRA = {"manter_dias": 3, "manter_fechamento_mes": False, "tipo_obsoleto_dias": 30}
PADRAO_LOGS = {"principal_dias": 30, "detalhe_dias": 7}


class ErroConfig(Exception):
    pass


@dataclass(frozen=True)
class Arquivo:
    caminho: Path
    tipo: str          # nome sem a data + extensão, ex.: "transferencia_lojas.pdf"
    data: dt.date


# ---------------------------------------------------------------------
# Configuração
# ---------------------------------------------------------------------
def carregar_config(caminho: Path = CONFIG) -> dict:
    dados = {}
    if Path(caminho).is_file():
        dados = yaml.safe_load(Path(caminho).read_text(encoding="utf-8")) or {}
    if not isinstance(dados, dict):
        raise ErroConfig(f"{Path(caminho).name}: o arquivo deve ser um mapa YAML")
    desconhecidas = set(dados) - {"padrao", "relatorios", "logs"}
    if desconhecidas:
        raise ErroConfig(f"{Path(caminho).name}: chave(s) desconhecida(s): {', '.join(sorted(desconhecidas))}")
    padrao = {**PADRAO_REGRA, **_validar(dados.get("padrao") or {}, "padrao")}
    relatorios = {nome: {**padrao, **_validar(r or {}, f"relatorios.{nome}")}
                  for nome, r in (dados.get("relatorios") or {}).items()}
    logs = {**PADRAO_LOGS, **(dados.get("logs") or {})}
    for k, v in logs.items():
        if k not in PADRAO_LOGS or not isinstance(v, int) or v < 1:
            raise ErroConfig(f"logs.{k}: use principal_dias/detalhe_dias com um número de dias >= 1")
    return {"padrao": padrao, "relatorios": relatorios, "logs": logs}


def _validar(regra: dict, onde: str) -> dict:
    desconhecidas = set(regra) - set(PADRAO_REGRA)
    if desconhecidas:
        raise ErroConfig(f"{onde}: chave(s) desconhecida(s): {', '.join(sorted(desconhecidas))}")
    for k in ("manter_dias", "tipo_obsoleto_dias"):
        if k in regra and (not isinstance(regra[k], int) or regra[k] < 0):
            raise ErroConfig(f"{onde}.{k}: use um número de dias >= 0")
    return regra


def regra_da_pasta(cfg: dict, pasta: str) -> dict:
    return cfg["relatorios"].get(pasta, cfg["padrao"])


# ---------------------------------------------------------------------
# Decisão (pura: não toca em disco além de listar a pasta)
# ---------------------------------------------------------------------
def arquivos_com_data(pasta: Path) -> list[Arquivo]:
    """Arquivos <tipo>_AAAA-MM-DD.xlsx/.pdf direto na pasta (subpastas ficam de fora)."""
    achados = []
    for f in pasta.iterdir():
        m = PADRAO_ARQUIVO.match(f.name)
        if not f.is_file() or not m:
            continue
        try:
            data = dt.date.fromisoformat(m["data"])
        except ValueError:
            continue
        achados.append(Arquivo(f, f"{m['tipo']}.{m['ext'].lower()}", data))
    return achados


def a_apagar(arquivos: list[Arquivo], regra: dict, hoje: dt.date) -> list[Arquivo]:
    """Quais arquivos de uma pasta saem, pela regra da pasta."""
    if not arquivos:
        return []
    ultima_rodada = max(a.data for a in arquivos)
    limite = hoje - dt.timedelta(days=regra["manter_dias"])
    mes_atual = (hoje.year, hoje.month)
    manter = set()
    por_tipo: dict[str, list[Arquivo]] = {}
    for a in arquivos:
        por_tipo.setdefault(a.tipo, []).append(a)
    for doc in por_tipo.values():
        recente = max(doc, key=lambda a: a.data)
        if (ultima_rodada - recente.data).days > regra["tipo_obsoleto_dias"]:
            continue                                  # tipo obsoleto: sai tudo, inclusive o mais recente
        manter.add(recente)
        manter.update(a for a in doc if a.data >= limite)
        if regra["manter_fechamento_mes"]:
            por_mes: dict[tuple[int, int], Arquivo] = {}
            for a in doc:
                mes = (a.data.year, a.data.month)
                if mes < mes_atual and (mes not in por_mes or a.data > por_mes[mes].data):
                    por_mes[mes] = a
            manter.update(por_mes.values())
    return sorted((a for a in arquivos if a not in manter), key=lambda a: (a.tipo, a.data))


def logs_a_apagar(pasta: Path, dias: int, hoje: dt.date) -> list[Path]:
    if not pasta.is_dir():
        return []
    limite = hoje - dt.timedelta(days=dias)
    saem = []
    for f in pasta.iterdir():
        m = PADRAO_LOG.match(f.name)
        if f.is_file() and m and dt.datetime.strptime(m["data"], "%Y%m%d").date() < limite:
            saem.append(f)
    return sorted(saem)


# ---------------------------------------------------------------------
# Execução
# ---------------------------------------------------------------------
def limpar(cfg: dict, hoje: dt.date, simular: bool = False, gold: Path = GOLD,
           logs: Path = LOGS) -> tuple[dict[str, int], list[Path]]:
    """Apaga (ou só lista, se simular). Devolve (removidos por pasta, arquivos que não deu para apagar)."""
    removidos: dict[str, int] = {}
    travados: list[Path] = []
    alvos: list[tuple[str, Path]] = []
    if gold.is_dir():
        for pasta in sorted(p for p in gold.iterdir() if p.is_dir()):
            regra = regra_da_pasta(cfg, pasta.name)
            alvos += [(pasta.name, a.caminho) for a in a_apagar(arquivos_com_data(pasta), regra, hoje)]
    alvos += [("logs", f) for f in logs_a_apagar(logs, cfg["logs"]["principal_dias"], hoje)]
    alvos += [("logs", f) for f in logs_a_apagar(logs / "detalhe", cfg["logs"]["detalhe_dias"], hoje)]

    for grupo, f in alvos:
        if simular:
            print(f"apagaria: {relativo(f)}")
        else:
            try:
                f.unlink()
            except PermissionError:
                travados.append(f)
                continue
            except FileNotFoundError:
                continue
            print(f"removido: {relativo(f)}")
        removidos[grupo] = removidos.get(grupo, 0) + 1
    return removidos, travados


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--simular", action="store_true", help="só mostra o que apagaria")
    ap.add_argument("--config", type=Path, default=CONFIG, help="arquivo de regras (padrão: retencao.yaml)")
    ap.add_argument("--hoje", type=dt.date.fromisoformat, help=argparse.SUPPRESS)   # para testes
    ap.add_argument("--detalhe", action="store_true", help=argparse.SUPPRESS)   # aceito por uniformidade
    args = ap.parse_args(argv)
    try:
        cfg = carregar_config(args.config)
    except ErroConfig as e:
        erro(str(e))
        return 1

    removidos, travados = limpar(cfg, args.hoje or dt.date.today(), args.simular)
    total = sum(removidos.values())
    por_pasta = ", ".join(f"{k} {v}" for k, v in sorted(removidos.items()))
    verbo = "seriam removidos" if args.simular else "removidos"
    print(f"{total} arquivo(s) {verbo}" + (f" ({por_pasta})" if total else ""))
    if travados:
        for f in travados:
            print(f"  não apagado (aberto em outro programa?): {relativo(f)}")
        alerta(f"{len(travados)} arquivo(s) antigo(s) não puderam ser apagados; feche-os e rode de novo")
        return CODIGO_ALERTA
    return 0


if __name__ == "__main__":
    sys.exit(main())
