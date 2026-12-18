"""Camada de dados do dashboard de clientes: lê o CRM (data/gold/crm) e as vendas (data/curated).

Somente leitura, com cache de 10 minutos. Precisa do crm_clientes.py rodado (clientes_segmentos.parquet) e da
fato_vendas com cod_cliente. As listas da semana (crm_listas.py) são opcionais.
Nada de CPF: a coluna nem é carregada.
"""
from pathlib import Path

import pandas as pd
import streamlit as st

RAIZ = Path(__file__).resolve().parents[2]
CUR = RAIZ / "data" / "curated"
CRM = RAIZ / "data" / "gold" / "crm"
ORDEM_SEG = ["VIP", "Nova", "Ativa", "Em risco", "Inativa", "Adormecida", "Revendedora", "Sem compra",
             "Fora do CRM"]
SEGMENTOS_ATIVOS = ["VIP", "Nova", "Ativa", "Em risco"]
COLS_CLIENTE = ["cod_cliente", "nome", "segmento", "loja_principal", "vendedora_principal", "canal", "compras",
                "recorrente", "primeira_compra", "ultima_compra", "dias_sem_compra", "valor_liquido",
                "valor_janela_vip", "ticket", "pct_desconto", "tamanhos_preferidos", "categorias_preferidas",
                "tem_whatsapp", "email_valido", "mes_aniversario", "bairro", "cidade", "ult_compra_alterdata",
                "motivo_fora", "tipo_carteira", "loja_carteira", "vendedora_carteira", "motivo_carteira"]


class SemDados(Exception):
    pass


@st.cache_data(ttl=600, show_spinner="Carregando dados...")
def carregar():
    """Devolve (clientes, vendas, data_ref). vendas = fato_vendas com loja e cod_cliente."""
    arq = CRM / "clientes_segmentos.parquet"
    if not arq.exists():
        raise SemDados("Falta data/gold/crm/clientes_segmentos.parquet. Rode: python crm_clientes.py")
    cli = pd.read_parquet(arq)
    cli = cli[[c for c in COLS_CLIENTE if c in cli.columns]]
    cli["segmento"] = pd.Categorical(cli["segmento"].astype(str), categories=ORDEM_SEG, ordered=True)
    for c in ["primeira_compra", "ultima_compra", "ult_compra_alterdata"]:
        if c in cli:
            cli[c] = pd.to_datetime(cli[c])

    fv = pd.read_parquet(CUR / "fato_vendas.parquet")
    if "cod_cliente" not in fv:
        raise SemDados("A fato_vendas não tem cod_cliente. Rode o transform.py da branch feat/crm.")
    lojas = pd.read_parquet(CUR / "dim_loja.parquet")[["cnpj", "loja", "codigo_loja"]]
    v = fv[["cnpj", "documento_id", "data", "cod_vendedor", "cod_cliente", "tipo_movimento", "quantidade",
            "valor_liquido"]].merge(lojas, on="cnpj", how="left")
    v["data"] = pd.to_datetime(v["data"])
    v["identificada"] = v["cod_cliente"].notna() & (v["cod_cliente"] != 1)
    return cli, v, v["data"].max()


@st.cache_data(ttl=600)
def listas_semana():
    """A lista mais recente gravada pelo crm_listas.py (pasta data/gold/crm/listas/AAAA-MM-DD) ou None."""
    pasta = CRM / "listas"
    semanas = sorted(p for p in pasta.glob("????-??-??") if (p / "lista_semana.parquet").exists()) \
        if pasta.exists() else []
    if not semanas:
        return None, []
    return {p.name: pd.read_parquet(p / "lista_semana.parquet").drop(columns=["celular", "link", "mensagem"],
                                                                       errors="ignore")
            for p in semanas}, [p.name for p in semanas]


def cupons(vendas: pd.DataFrame) -> pd.DataFrame:
    """Um cupom por linha: data, loja, cliente, identificada e valor líquido (vendas − devoluções − trocas)."""
    return (vendas.groupby(["cnpj", "documento_id"])
            .agg(data=("data", "min"), loja=("loja", "first"), cod_cliente=("cod_cliente", "first"),
                 identificada=("identificada", "first"), valor=("valor_liquido", "sum"),
                 venda=("tipo_movimento", lambda s: (s == "Venda").any()))
            .reset_index())


def filtrar_vendas(v, f):
    ini, fim = f["periodo"]
    m = v["data"].between(pd.Timestamp(ini), pd.Timestamp(fim))
    if f["lojas"]:
        m &= v["loja"].isin(f["lojas"])
    return v[m]


def filtrar_clientes(c, f, col_loja="loja_principal"):
    if f["lojas"]:
        c = c[c[col_loja].isin(f["lojas"])]
    return c
