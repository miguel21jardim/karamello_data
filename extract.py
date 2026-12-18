"""Extração incremental Microvix -> Parquet (camada raw).

Uso:
    python extract.py lojas       # confere CNPJs do grupo e salva cadastro das lojas
    python extract.py produtos    # cadastro de produtos (paginação de 5000 por timestamp)
    python extract.py movimento   # vendas; 1ª vez carrega histórico em janelas mensais
    python extract.py estoque     # saldo atual por produto e loja (paginação de 10000 por timestamp)
    python extract.py vendedores  # cadastro de vendedoras de cada loja (cópia completa a cada execução)
    python extract.py clientes    # cadastro de clientes (incremental por timestamp, atualiza o snapshot)
    python extract.py tudo
"""
import argparse
import datetime as dt
import json
from pathlib import Path

import pandas as pd
import yaml

from caminhos import CONFIG, RAIZ
from client import MicrovixClient
from log_etapa import ativar_detalhe, aviso, detalhe

CFG = yaml.safe_load(CONFIG.read_text(encoding="utf-8"))
DATA = RAIZ / CFG.get("pasta_dados", "data")
STATE_FILE = DATA / "state.json"
LIMITE_PRODUTOS = 5000
LIMITE_ESTOQUE = 10000
LIMITE_CLIENTES = 5000
HOJE = dt.date.today()
EXECUCAO = dt.datetime.now().strftime("%Y%m%d_%H%M%S")


# ---------- estado (último timestamp por método|cnpj) ----------
def carregar_state() -> dict:
    return json.loads(STATE_FILE.read_text()) if STATE_FILE.exists() else {}


def salvar_state(state: dict) -> None:
    STATE_FILE.parent.mkdir(parents=True, exist_ok=True)
    tmp = STATE_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(state, indent=2))
    tmp.replace(STATE_FILE)  # escrita atômica


# ---------- helpers ----------
def gravar_raw(df: pd.DataFrame, metodo: str, cnpj: str, sufixo: str) -> Path:
    df = df.assign(_cnpj_consulta=cnpj, _extraido_em=dt.datetime.now().isoformat(timespec="seconds"))
    pasta = DATA / "raw" / metodo / f"cnpj={cnpj}"
    pasta.mkdir(parents=True, exist_ok=True)
    caminho = pasta / f"{EXECUCAO}_{sufixo}.parquet"
    df.to_parquet(caminho, index=False)
    return caminho


def max_ts(df: pd.DataFrame) -> int:
    return int(pd.to_numeric(df["timestamp"]).max())


def janelas_mensais(inicio: dt.date, fim: dt.date):
    atual = inicio.replace(day=1)
    while atual <= fim:
        proximo = (atual.replace(day=28) + dt.timedelta(days=4)).replace(day=1)
        yield max(atual, inicio), min(proximo - dt.timedelta(days=1), fim)
        atual = proximo


# ---------- métodos ----------
def extrair_lojas(cli: MicrovixClient) -> None:
    grupo = cli.chamar("LinxGrupoLojas", Grupo=CFG.get("grupo") or None)
    detalhe(grupo.to_string(index=False))

    cnpjs_grupo = set(grupo["CNPJ"].astype(str)) if "CNPJ" in grupo else set()
    faltando = set(CFG["cnpjs"]) - cnpjs_grupo
    if faltando:
        aviso(f"CNPJs do config que não aparecem no grupo: {', '.join(sorted(faltando))}")

    lojas = [cli.chamar("LinxLojas", cnpjEmp=c) for c in CFG["cnpjs"]]
    destino = DATA / "raw" / "LinxLojas"
    destino.mkdir(parents=True, exist_ok=True)
    pd.concat(lojas, ignore_index=True).to_parquet(destino / "lojas.parquet", index=False)  # snapshot
    print(f"lojas: {len(grupo)} CNPJs no grupo, {sum(len(x) for x in lojas)} lojas salvas")


def extrair_vendedores(cli: MicrovixClient) -> None:
    """Cadastro de vendedoras (LinxVendedores) de cada loja. O volume é pequeno: baixa tudo e substitui a cópia
    anterior (raw/LinxVendedores/vendedores.parquet). CPF, telefone, e-mail e endereço ficam fora."""
    campos = ["cod_vendedor", "nome_vendedor", "nome_exibicao", "tipo_vendedor", "ativo", "data_admissao",
              "data_saida", "cargo", "funcao", "dt_upd", "timestamp"]
    partes = []
    for cnpj in CFG["cnpjs"]:
        df = cli.chamar("LinxVendedores", cnpjEmp=cnpj)
        detalhe(f"LinxVendedores {cnpj}: {len(df)} vendedores")
        if len(df):
            partes.append(df[[c for c in campos if c in df.columns]].assign(_cnpj_consulta=cnpj))
    if not partes:
        aviso("LinxVendedores não devolveu nenhum vendedor")
        return
    destino = DATA / "raw" / "LinxVendedores"
    destino.mkdir(parents=True, exist_ok=True)
    tudo = pd.concat(partes, ignore_index=True)
    tudo["_extraido_em"] = dt.datetime.now().isoformat(timespec="seconds")
    tudo.to_parquet(destino / "vendedores.parquet", index=False)   # snapshot
    print(f"vendedores: {len(tudo)} registros em {len(partes)} lojas")


def extrair_produtos(cli: MicrovixClient, state: dict) -> None:
    # Cadastro de produto é do portal: basta consultar por um CNPJ.
    cnpj = CFG["cnpjs"][0]
    k = f"LinxProdutos|{cnpj}"
    ts, lote, total = state.get(k, 0), 0, 0
    while True:
        df = cli.chamar(
            "LinxProdutos", cnpjEmp=cnpj,
            dt_update_inicio="2000-01-01", dt_update_fim=HOJE.isoformat(), timestamp=ts,
        )
        if df.empty:
            break
        lote += 1
        gravar_raw(df, "LinxProdutos", cnpj, f"lote{lote:03d}")
        ts = state[k] = max_ts(df)
        salvar_state(state)  # salva a cada lote: se cair, retoma de onde parou
        total += len(df)
        detalhe(f"LinxProdutos lote {lote}: {len(df)} registros (timestamp {ts})")
        if len(df) < LIMITE_PRODUTOS:
            break
    print(f"produtos: {total:,} registros novos/alterados")


def extrair_movimento(cli: MicrovixClient, state: dict) -> None:
    inicio = dt.date.fromisoformat(CFG["inicio_historico"])
    total, cargas = 0, 0
    for cnpj in CFG["cnpjs"]:
        k = f"LinxMovimento|{cnpj}"

        if k not in state:  # carga inicial, mês a mês, timestamp 0
            cargas += 1
            ts_max = 0
            for ini, fim in janelas_mensais(inicio, HOJE):
                df = cli.chamar("LinxMovimento", cnpjEmp=cnpj, timestamp=0,
                                data_inicial=ini.isoformat(), data_fim=fim.isoformat())
                detalhe(f"{cnpj} {ini:%Y-%m}: {len(df)} linhas")
                total += len(df)
                if not df.empty:
                    gravar_raw(df, "LinxMovimento", cnpj, f"{ini:%Y%m}")
                    ts_max = max(ts_max, max_ts(df))
            state[k] = ts_max
            salvar_state(state)

        else:  # incremental: janela inteira, só o que mudou depois do último timestamp
            df = cli.chamar("LinxMovimento", cnpjEmp=cnpj, timestamp=state[k],
                            data_inicial=inicio.isoformat(), data_fim=HOJE.isoformat())
            detalhe(f"{cnpj} incremental: {len(df)} linhas")
            total += len(df)
            if not df.empty:
                gravar_raw(df, "LinxMovimento", cnpj, "inc")
                state[k] = max_ts(df)
                salvar_state(state)
    extra = f" (carga inicial em {cargas} loja(s))" if cargas else ""
    print(f"movimento: {total:,} linhas novas/alteradas em {len(CFG['cnpjs'])} lojas{extra}")


def extrair_estoque(cli: MicrovixClient, state: dict) -> None:
    # retornar_saldo_zero=1: traz todos os produtos da loja (inclusive saldo 0), paginado por
    # timestamp. Os demais filtros são ignorados, mas as datas são obrigatórias na chamada.
    total = 0
    for cnpj in CFG["cnpjs"]:
        k = f"LinxProdutosDetalhes|{cnpj}"
        ts, lote = state.get(k, 0), 0
        while True:
            df = cli.chamar(
                "LinxProdutosDetalhes", cnpjEmp=cnpj, retornar_saldo_zero=1, timestamp=ts,
                data_mov_ini=CFG["inicio_historico"], data_mov_fim=HOJE.isoformat(),
            )
            if df.empty:
                break
            lote += 1
            gravar_raw(df, "LinxProdutosDetalhes", cnpj, f"lote{lote:03d}")
            ts = state[k] = max_ts(df)
            salvar_state(state)
            total += len(df)
            detalhe(f"{cnpj} estoque lote {lote}: {len(df)} registros")
            if len(df) < LIMITE_ESTOQUE:
                break
    print(f"estoque: {total:,} registros novos/alterados em {len(CFG['cnpjs'])} lojas")


def extrair_clientes(cli: MicrovixClient, state: dict) -> None:
    # Cadastro de clientes é do portal: basta um CNPJ. Diferente das outras etapas, o raw é um SNAPSHOT
    # único (raw/LinxClientesFornec/clientes.parquet, já usado pelo verificar_clientes.py e pelo
    # exportar_contatos_nube.py): busca só o que mudou desde o último timestamp e faz o upsert por cod_cliente.
    cnpj = CFG["cnpjs"][0]
    k = f"LinxClientesFornec|{cnpj}"
    arq = DATA / "raw" / "LinxClientesFornec" / "clientes.parquet"
    atual = pd.read_parquet(arq) if arq.exists() else pd.DataFrame()
    ts = state.get(k)
    if ts is None:  # 1ª vez nesta etapa: continua do snapshot que já existe (ou do zero)
        ts = int(pd.to_numeric(atual["timestamp"]).max()) if "timestamp" in atual else 0
    novos, lote = [], 0
    while True:
        df = cli.chamar("LinxClientesFornec", cnpjEmp=cnpj, data_inicial="1900-01-01",
                        data_fim=HOJE.isoformat(), timestamp=ts)
        if df.empty:
            break
        lote += 1
        df.columns = [c.lower() for c in df.columns]
        novos.append(df)
        ts = max_ts(df)
        detalhe(f"LinxClientesFornec lote {lote}: {len(df)} registros (timestamp {ts})")
        if len(df) < LIMITE_CLIENTES:
            break
    if novos:
        todos = pd.concat([atual] + novos, ignore_index=True)
        todos = (todos.assign(_ts=pd.to_numeric(todos["timestamp"]))
                 .sort_values("_ts").drop_duplicates("cod_cliente", keep="last").drop(columns="_ts"))
        arq.parent.mkdir(parents=True, exist_ok=True)
        tmp = arq.with_suffix(".tmp")
        todos.to_parquet(tmp, index=False)
        tmp.replace(arq)  # escrita atômica: quem lê o snapshot nunca pega arquivo pela metade
    state[k] = ts
    salvar_state(state)  # só depois de gravar o snapshot
    print(f"clientes: {sum(len(d) for d in novos):,} cadastros novos/alterados")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("etapa", choices=["lojas", "produtos", "movimento", "estoque", "vendedores", "clientes", "tudo"])
    ap.add_argument("--detalhe", action="store_true", help="mostra linhas por loja e por lote")
    args = ap.parse_args()
    etapa = args.etapa
    ativar_detalhe(args.detalhe)

    cli = MicrovixClient(CFG["chave"], CFG["url"])
    state = carregar_state()
    if etapa in ("lojas", "tudo"):
        extrair_lojas(cli)
    if etapa in ("produtos", "tudo"):
        extrair_produtos(cli, state)
    if etapa in ("movimento", "tudo"):
        extrair_movimento(cli, state)
    if etapa in ("estoque", "tudo"):
        extrair_estoque(cli, state)
    if etapa in ("vendedores", "tudo"):
        extrair_vendedores(cli)
    if etapa == "clientes":
        extrair_clientes(cli, state)
    elif etapa == "tudo":
        # o cadastro de clientes serve só ao CRM: se falhar, avisa e não derruba a extração (etapa crítica)
        try:
            extrair_clientes(cli, state)
        except Exception as e:  # noqa: BLE001
            aviso(f"clientes: falhou ({e}); o cadastro de clientes fica como estava")


if __name__ == "__main__":
    main()
