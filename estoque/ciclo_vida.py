"""Etapa 4: métricas de ciclo de vida por SKU x loja, modelo x loja e modelo consolidado.

Modelo = referência (agrupa cores e tamanhos), como no gold.py. Coleção atual detectada com a mesma
regra do gold.py: maior id_colecao entre as coleções que venderam nos últimos 30 dias.
"""
import datetime as dt

import numpy as np
import pandas as pd

from . import config as C
from .saldo import FLUXOS


# ---------------------------------------------------------------------------
# Produto e coleção (mesmas regras do gold.py)
# ---------------------------------------------------------------------------
def ler_produtos(con) -> pd.DataFrame:
    """dim_produto + id_colecao e linha da raw (gold.py faz o mesmo em prod_extra)."""
    raw = (C.RAW / "LinxProdutos").as_posix()
    return con.sql(f"""
    with extra as (
        select try_cast(cod_produto as bigint)                         as cod_produto,
               try_cast(id_colecao as integer)                         as id_colecao,
               coalesce(nullif(trim(desc_linha), ''), '(sem linha)')   as linha
        from read_parquet('{raw}/**/*.parquet', union_by_name = true)
        qualify row_number() over (partition by cod_produto
                                   order by try_cast("timestamp" as bigint) desc, _extraido_em desc) = 1
    )
    select p.cod_produto, coalesce(p.referencia, '(sem referência)') as referencia, p.nome, p.cor,
           p.tamanho, p.ordem_tamanho, p.categoria, p.subcategoria, p.colecao, x.id_colecao, x.linha
    from read_parquet('{(C.CURATED / "dim_produto.parquet").as_posix()}') p
    left join extra x using (cod_produto)
    """).df()


def detectar_colecao_atual(fato_vendas: pd.DataFrame, produtos: pd.DataFrame) -> str:
    """Maior id_colecao entre as coleções que venderam nos últimos 30 dias (regra do gold.py)."""
    data_ref = pd.to_datetime(fato_vendas["data"]).max()
    ini = data_ref - pd.Timedelta(days=C.JANELA_VENDA_MEDIA - 1)
    v = fato_vendas[pd.to_datetime(fato_vendas["data"]) >= ini].merge(produtos, on="cod_produto")
    v = v[v["colecao"].notna()].sort_values("id_colecao", ascending=False, na_position="last")
    return v["colecao"].iat[0]


def nome_base(nomes):
    """Nome "limpo" da referência: prefixo comum aos nomes dos SKUs (cópia da função do gold.py)."""
    nomes = [n for n in nomes if n]
    if not nomes:
        return None
    pref = nomes[0]
    for n in nomes[1:]:
        while not n.startswith(pref):
            pref = pref[:-1]
    if any(len(n) > len(pref) and n[len(pref)] != " " for n in nomes):
        pref = pref[: pref.rfind(" ")] if " " in pref else ""
    return pref.strip() or nomes[0]


def atributos_modelo(produtos: pd.DataFrame) -> pd.DataFrame:
    g = produtos.groupby("referencia")
    return pd.DataFrame({
        "produto": g["nome"].apply(lambda s: nome_base(list(s))),
        "linha": g["linha"].agg(lambda s: s.mode().iat[0] if s.notna().any() else None),
        "categoria": g["categoria"].agg(lambda s: s.mode().iat[0] if s.notna().any() else None),
        "colecao": g["colecao"].agg(lambda s: s.mode().iat[0] if s.notna().any() else None),
    }).reset_index()


def dias_janela_cobertura(fato_vendas: pd.DataFrame, skus, data_ref) -> int:
    """Igual ao gold.py: se a coleção vende há menos de 30 dias, a média usa só os dias desde a 1ª venda."""
    v = fato_vendas[fato_vendas["cod_produto"].isin(skus)]
    if v.empty:
        return C.JANELA_VENDA_MEDIA
    primeira = pd.to_datetime(v["data"]).min()
    return int(max(1, min(C.JANELA_VENDA_MEDIA, (pd.Timestamp(data_ref) - primeira).days + 1)))


# ---------------------------------------------------------------------------
# Métricas
# ---------------------------------------------------------------------------
def preparar_painel(saldo: pd.DataFrame, nivel: str) -> pd.DataFrame:
    """Acrescenta ao saldo diário as colunas usadas nas métricas.

    recebido: o que entrou como estoque "novo" para aquele nível.
      - loja: implantação + compras + ajustes de entrada + transferências recebidas
      - consolidado: implantação + compras + ajustes de entrada (transferência entre lojas é interna)
    estoque: saldo >= 0 (saldo negativo vira 0 ao somar SKUs, como o gold.py faz com o estoque atual)
    """
    p = saldo.copy()
    p["recebido"] = p["implantacao"] + p["compras"] + p["ajustes_entrada"]
    if nivel == "loja":
        p["recebido"] += p["transferencias_entrada"]
    p["entrada_inicial"] = p["implantacao"] + p["ajustes_entrada"]
    p["estoque"] = p["saldo_fechamento"].clip(lower=0)
    return p


def agregar_painel(p: pd.DataFrame, chave) -> pd.DataFrame:
    cols = list(FLUXOS) + ["recebido", "entrada_inicial", "estoque", "saldo_fechamento"]
    return p.groupby(list(chave) + ["data"], as_index=False)[cols].sum()


def metricas(p: pd.DataFrame, chave, data_ref, dias_cobertura: int, data_inicial_base) -> pd.DataFrame:
    """Métricas de ciclo de vida para cada grupo `chave` de um painel diário (preparar/agregar_painel).

    `data_inicial_base`: {cnpj: data em que a base da loja começa}. Sem cnpj na chave, vale a menor.
    """
    chave = list(chave)
    data_ref = pd.Timestamp(data_ref)
    p = p[p["data"] <= data_ref].copy()
    lim = C.LIMIAR_ESGOTADO
    g = p.groupby(chave)

    # primeira entrada = primeiro dia com movimento que aumenta o saldo do nível analisado. Usa o
    # "recebido" (no consolidado, transferência entre lojas não aumenta o saldo total); quem nunca
    # recebeu (ex.: só troca/devolução) cai no primeiro dia com qualquer entrada.
    d0 = (p[p["recebido"] > 0].groupby(chave)["data"].min()
          .combine_first(p[p["entradas"] > 0].groupby(chave)["data"].min())
          .rename("data_primeira_entrada"))
    p = p.join(d0, on=chave)
    p["dia"] = (p["data"] - p["data_primeira_entrada"]).dt.days

    out = pd.DataFrame(index=g.size().index)
    out = out.join(d0)
    dia0 = p[p["dia"] == 0]
    impl_dia0 = dia0.groupby(chave)["entrada_inicial"].sum() > 0
    out["entrada_na_implantacao"] = impl_dia0.reindex(out.index).fillna(False)
    if "cnpj" in chave:
        base = pd.Series(out.index.get_level_values("cnpj").map(data_inicial_base), index=out.index)
    else:
        base = pd.Series(min(data_inicial_base.values()), index=out.index)
    out["entrada_na_implantacao"] = (out["entrada_na_implantacao"].astype(bool) |
                                     (out["data_primeira_entrada"] <= base))

    vendeu = p[p["vendas_brutas"] > 0].groupby(chave)["data"]
    out["data_primeira_venda"] = vendeu.min()
    out["data_ultima_venda"] = vendeu.max()

    out["quantidade_recebida"] = g["recebido"].sum()
    out["vendas_brutas"] = g["vendas_brutas"].sum()
    out["devolucoes_cliente"] = g["devolucoes_cliente"].sum()
    out["vendas_liquidas"] = g["vendas_liquidas"].sum()
    out["trocas_cliente"] = g["trocas_cliente"].sum()
    out["transferencias_entrada"] = g["transferencias_entrada"].sum()
    out["transferencias_saida"] = g["transferencias_saida"].sum()
    ultimo = p[p["data"] == data_ref].set_index(chave)
    out["saldo_atual"] = ultimo["estoque"].reindex(out.index).fillna(0)

    out["sell_through"] = out["vendas_liquidas"] / out["quantidade_recebida"].where(out["quantidade_recebida"] > 0)
    idade = (data_ref - out["data_primeira_entrada"]).dt.days
    for n in C.JANELAS_SELL_THROUGH:
        jan = p[(p["dia"] >= 0) & (p["dia"] < n)].groupby(chave)[["vendas_liquidas", "recebido"]].sum()
        st = jan["vendas_liquidas"] / jan["recebido"].where(jan["recebido"] > 0)
        out[f"sell_through_{n}d"] = st.reindex(out.index).where(idade >= n - 1)

    # esgotar: primeiro dia, depois de ter tido estoque, em que o saldo chega ao limiar
    teve = p[p["estoque"] > lim].groupby(chave)["data"].min().rename("_primeiro_com_estoque")
    p = p.join(teve, on=chave)
    apos = p[p["data"] > p["_primeiro_com_estoque"]]
    zerou = apos[apos["estoque"] <= lim]
    esgotou = zerou.groupby(chave)["data"].min()
    out["data_esgotou"] = esgotou
    out["dias_ate_esgotar"] = (out["data_esgotou"] - out["data_primeira_entrada"]).dt.days

    out["dias_em_estoque"] = p[p["estoque"] > lim].groupby(chave).size().reindex(out.index).fillna(0).astype(int)
    out["dias_em_ruptura"] = zerou.groupby(chave).size().reindex(out.index).fillna(0).astype(int)
    out["idade_estoque_dias"] = idade
    out["dias_desde_ultima_venda"] = ((data_ref - out["data_ultima_venda"]).dt.days
                                      .where(out["saldo_atual"] > 0))
    out["velocidade_venda_dia"] = out["vendas_liquidas"] / out["dias_em_estoque"].where(out["dias_em_estoque"] > 0)

    ini_jan = data_ref - pd.Timedelta(days=dias_cobertura - 1)
    v_jan = p[p["data"] >= ini_jan].groupby(chave)["vendas_liquidas"].sum()
    out["vendas_liquidas_janela"] = v_jan.reindex(out.index).fillna(0)
    out["venda_media_dia"] = out["vendas_liquidas_janela"] / dias_cobertura
    media = out["venda_media_dia"].where(out["venda_media_dia"] > 0)
    out["cobertura_dias"] = np.where(out["saldo_atual"] <= 0, 0.0, out["saldo_atual"] / media)
    out["classificacao_cobertura"] = out["cobertura_dias"].map(_classe_cobertura)
    out["classificacao_ciclo_vida"] = out.apply(_classe_ciclo_vida, axis=1)
    return out.reset_index()


def _classe_cobertura(cob):
    """Mesmas faixas do gold.py."""
    if pd.isna(cob):
        return "Sem venda"
    if cob < C.COB_BAIXA:
        return "Baixa"
    if cob <= C.COB_EXCESSO:
        return "Adequada"
    return "Excesso"


def _classe_ciclo_vida(r) -> str:
    if r["quantidade_recebida"] <= 0 and r["vendas_brutas"] <= 0:
        return "sem_recebimento"
    if pd.isna(r["data_primeira_venda"]):
        if r["idade_estoque_dias"] < C.DIAS_NOVO:
            return "novo"
        return "sem_venda"
    if r["saldo_atual"] > 0 and pd.notna(r["dias_desde_ultima_venda"]) and \
            r["dias_desde_ultima_venda"] > C.DIAS_PARADO:
        return "parado"
    if pd.notna(r["dias_ate_esgotar"]) and r["dias_ate_esgotar"] <= C.DIAS_ESGOTOU_RAPIDO:
        return "esgotou_rapido"
    if r["saldo_atual"] > 0 and pd.isna(r["cobertura_dias"]):
        return "parado"
    if pd.notna(r["cobertura_dias"]) and r["cobertura_dias"] > C.COB_EXCESSO:
        return "lento"
    return "saudavel"


# ---------------------------------------------------------------------------
# Série semanal
# ---------------------------------------------------------------------------
def evolucao_semanal(p: pd.DataFrame, chave) -> pd.DataFrame:
    """Por grupo e semana (segunda a domingo): saldo médio, saldo final, entradas, vendas e cobertura."""
    chave = list(chave)
    p = p.assign(semana_inicio=p["data"] - pd.to_timedelta(p["data"].dt.weekday, unit="D"))
    p = p.sort_values(chave + ["data"])
    g = p.groupby(chave + ["semana_inicio"])
    s = g.agg(dias_na_semana=("data", "size"), saldo_medio=("estoque", "mean"),
              saldo_final=("estoque", "last"), entradas=("recebido", "sum"),
              transferencias_entrada=("transferencias_entrada", "sum"),
              transferencias_saida=("transferencias_saida", "sum"),
              vendas_brutas=("vendas_brutas", "sum"), devolucoes_cliente=("devolucoes_cliente", "sum"),
              vendas_liquidas=("vendas_liquidas", "sum")).reset_index()
    media = (s["vendas_liquidas"] / s["dias_na_semana"]).where(s["vendas_liquidas"] > 0)
    s["cobertura_dias"] = np.where(s["saldo_final"] <= 0, 0.0, s["saldo_final"] / media)
    s["semana"] = s["semana_inicio"].dt.strftime("%G-S%V")
    return s
