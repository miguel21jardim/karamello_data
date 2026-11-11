"""Camada de dados do dashboard: lê data/curated (e o id da coleção na raw) e aplica os filtros.

Somente leitura. A base é pequena (milhares de linhas), então tudo é carregado uma vez em pandas,
com cache de 10 minutos, e os filtros são aplicados em memória.
"""
import datetime as dt
from pathlib import Path

import duckdb
import pandas as pd
import streamlit as st

RAIZ = Path(__file__).resolve().parent.parent
CUR = RAIZ / "data" / "curated"
RAW = RAIZ / "data" / "raw"
REF = RAIZ / "ref"
JANELA_DIAS = 30  # mesma janela do gold.py para achar a coleção atual


def nome_base(nomes):
    """Nome "limpo" da referência: prefixo comum aos nomes dos SKUs (mesma regra do gold.py)."""
    nomes = [n for n in nomes if n]
    if not nomes:
        return None
    pref = nomes[0]
    for n in nomes[1:]:
        while not n.startswith(pref):
            pref = pref[:-1]
    if any(len(n) > len(pref) and n[len(pref)] != " " for n in nomes):
        pref = pref[: pref.rfind(" ")] if " " in pref else ""
    return " ".join(pref.split()) or nomes[0]


@st.cache_data(ttl=600, show_spinner="Carregando dados...")
def carregar():
    """Devolve (vendas, estoque, produtos, colecoes) já com as dimensões juntadas."""
    con = duckdb.connect()
    con.execute(f"create view dim_produto as select * from read_parquet('{(CUR / 'dim_produto.parquet').as_posix()}')")
    con.execute(f"create view dim_loja as select * from read_parquet('{(CUR / 'dim_loja.parquet').as_posix()}')")
    con.execute(f"create view cores as select * from read_csv('{(REF / 'cores.csv').as_posix()}', header = true)")

    # dimensão de SKU com família de cor (o de-para ignora acento e caixa)
    produtos = con.sql("""
        select p.cod_produto,
               coalesce(p.referencia, '(sem referência)')  as referencia,
               p.nome,
               coalesce(p.cor, '(sem cor)')                as cor,
               coalesce(c.familia, 'Sem família')          as familia_cor,
               coalesce(p.tamanho, '(sem tamanho)')        as tamanho,
               coalesce(p.ordem_tamanho, 999)              as ordem_tamanho,
               coalesce(p.grupo_tamanho, 'Outros')         as grupo_tamanho,
               coalesce(p.categoria, '(sem categoria)')    as categoria,
               coalesce(p.subcategoria, '(sem subcategoria)') as subcategoria,
               coalesce(p.colecao, '(sem coleção)')        as colecao
        from dim_produto p
        left join cores c on strip_accents(upper(trim(c.cor))) = strip_accents(upper(trim(p.cor)))
    """).df()
    # tira o tamanho e a cor do fim do nome do SKU antes do prefixo comum (ref com um só SKU ficaria "... PRETO G")
    def sem_sufixo(r):
        n = " ".join(str(r["nome"] or "").split())
        for suf in (r["tamanho"], r["cor"]):
            if suf and n.upper().endswith(" " + str(suf).upper()):
                n = n[: -len(str(suf)) - 1]
        return n
    produtos["nome"] = produtos.apply(sem_sufixo, axis=1)
    nomes = produtos.groupby("referencia")["nome"].apply(lambda s: nome_base(list(s))).rename("produto")
    produtos = produtos.drop(columns="nome").merge(nomes, on="referencia")

    lojas = con.sql("select cnpj, loja from dim_loja").df()

    vendas = con.sql(f"""
        select data, cnpj, cod_produto, quantidade, valor_liquido
        from read_parquet('{(CUR / 'fato_vendas.parquet').as_posix()}')
    """).df()
    vendas["data"] = pd.to_datetime(vendas["data"])
    vendas = vendas.merge(produtos, on="cod_produto", how="left").merge(lojas, on="cnpj", how="left")

    # estoque negativo (erro de lançamento) conta como zero
    estoque = con.sql(f"""
        select cnpj, cod_produto, greatest(estoque, 0) as estoque
        from read_parquet('{(CUR / 'fato_estoque.parquet').as_posix()}')
    """).df()
    estoque = estoque.merge(produtos, on="cod_produto", how="left").merge(lojas, on="cnpj", how="left")

    # ordem das coleções pelo id_colecao do Microvix (não está na curated: vem da raw)
    try:
        ids = con.sql(f"""
            select try_cast(cod_produto as bigint) as cod_produto, try_cast(id_colecao as integer) as id_colecao
            from read_parquet('{(RAW / 'LinxProdutos').as_posix()}/**/*.parquet', union_by_name = true)
            qualify row_number() over (partition by cod_produto
                                       order by try_cast("timestamp" as bigint) desc, _extraido_em desc) = 1
        """).df()
        id_col = (produtos.merge(ids, on="cod_produto").groupby("colecao")["id_colecao"].max())
    except duckdb.Error:
        id_col = pd.Series(dtype=float)

    data_ref = vendas["data"].max()
    recentes = vendas.loc[vendas["data"] > data_ref - pd.Timedelta(days=JANELA_DIAS), "colecao"].dropna().unique()
    colecoes = (pd.DataFrame({"colecao": sorted(produtos["colecao"].unique())})
                .assign(id_colecao=lambda d: d["colecao"].map(id_col),
                        vendeu_30d=lambda d: d["colecao"].isin(recentes))
                .sort_values("id_colecao", ascending=False, na_position="last"))
    return vendas, estoque, colecoes


def colecao_atual(colecoes):
    """Maior id_colecao entre as coleções que venderam nos últimos 30 dias (regra do gold.py)."""
    c = colecoes[colecoes["vendeu_30d"] & (colecoes["colecao"] != "(sem coleção)")]
    return c["colecao"].iat[0] if len(c) else None


def filtrar(df, f, com_data=True):
    """Aplica os filtros globais. O estoque é a foto atual, então não leva filtro de data."""
    m = pd.Series(True, index=df.index)
    if f["colecoes"]:
        m &= df["colecao"].isin(f["colecoes"])
    if f["lojas"]:
        m &= df["loja"].isin(f["lojas"])
    if f["categorias"]:
        m &= df["categoria"].isin(f["categorias"])
    if f["subcategorias"]:
        m &= df["subcategoria"].isin(f["subcategorias"])
    if com_data and "data" in df:
        ini, fim = f["periodo"]
        m &= df["data"].between(pd.Timestamp(ini), pd.Timestamp(fim))
    return df[m]


def resumo(vendas, estoque, por):
    """Peças, faturamento, % de participação, estoque atual e sell-through agrupados por `por`."""
    por = [por] if isinstance(por, str) else list(por)
    v = vendas.groupby(por, dropna=False).agg(pecas=("quantidade", "sum"), faturamento=("valor_liquido", "sum"))
    e = estoque.groupby(por, dropna=False).agg(estoque=("estoque", "sum"))
    r = v.join(e, how="outer").fillna(0).reset_index()
    r["pct_pecas"] = r["pecas"] / r["pecas"].sum() if r["pecas"].sum() else 0.0
    r["pct_faturamento"] = r["faturamento"] / r["faturamento"].sum() if r["faturamento"].sum() else 0.0
    r["pct_estoque"] = r["estoque"] / r["estoque"].sum() if r["estoque"].sum() else 0.0
    base = r["pecas"].clip(lower=0) + r["estoque"]
    r["sell_through"] = (r["pecas"].clip(lower=0) / base).where(base > 0)
    return r.sort_values("faturamento", ascending=False)


def sell_through_total(vendas, estoque):
    pecas = max(vendas["quantidade"].sum(), 0)
    base = pecas + estoque["estoque"].sum()
    return pecas / base if base else None
