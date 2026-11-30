"""Regras da proposta de transferência (Anexo T1 v2, seções B e C), como funções puras.

Nível de cálculo (seção B, proposta da engenharia): a decisão é tomada na REFERÊNCIA x loja
(a venda por SKU x loja é esparsa demais: mediana de 1 peça). Cor e tamanho só entram na hora de
escolher quais peças mandar (alocacao.py). Assim, um SKU sem venda numa loja onde a referência vende
nunca é lido como "a loja não vende".
"""
import datetime as dt
import math

import numpy as np
import pandas as pd

from .config import Parametros

ORIGENS_RECEBIMENTO = {"Transferência", "Compra"}

# tipos de loja numa referência
CENTRAL, PARADA, EXCESSO, RECEPTORA, NEUTRA, NOVA = (
    "doadora_central", "doadora_parada", "doadora_excesso", "receptora", "neutra", "bloqueada_nova")


def arred(x: float) -> int:
    """Arredonda meio para cima (2,5 -> 3), sem o arredondamento bancário do Python."""
    return int(math.floor(x + 0.5))


def inicio_janela(data_ref: dt.date, dias: int) -> pd.Timestamp:
    return pd.Timestamp(data_ref) - pd.Timedelta(days=dias - 1)


def vendas_na_janela(vendas: pd.DataFrame, data_ref: dt.date, dias: int) -> pd.DataFrame:
    return vendas[vendas["data"] >= inicio_janela(data_ref, dias)]


# ---------------------------------------------------------------------------
# Coleção atual e rankings
# ---------------------------------------------------------------------------
def colecao_atual(vendas_janela: pd.DataFrame, produtos: pd.DataFrame) -> str | None:
    """Mesma regra do gold.py: maior id_colecao entre as coleções que venderam na janela."""
    v = vendas_janela.merge(produtos[["cod_produto", "colecao", "id_colecao"]], on="cod_produto")
    v = v[v["id_colecao"].notna()]
    return None if v.empty else v.sort_values("id_colecao", ascending=False)["colecao"].iat[0]


def ranking_lojas(vendas_janela: pd.DataFrame, lojas: pd.DataFrame) -> pd.DataFrame:
    """Lojas físicas por peças vendidas na janela (todas as coleções). Matriz fora.
    Empate: maior faturamento, depois código da loja. posicao 1 = loja que mais vende."""
    fis = lojas[lojas["fisica"]]
    v = vendas_janela.groupby("cnpj").agg(pecas=("quantidade", "sum"), faturamento=("valor_liquido", "sum"))
    r = fis.join(v, on="cnpj").fillna({"pecas": 0, "faturamento": 0})
    r = r.sort_values(["pecas", "faturamento", "codigo_loja"], ascending=[False, False, True])
    r["posicao"] = range(1, len(r) + 1)
    r["participacao"] = r["pecas"].clip(lower=0) / max(r["pecas"].clip(lower=0).sum(), 1)
    return r.reset_index(drop=True)


def ranking_lojas_por_colecao(vendas_janela: pd.DataFrame, lojas: pd.DataFrame,
                              produtos: pd.DataFrame) -> pd.DataFrame:
    """Posição de cada loja física em cada coleção (mesma regra, venda só da coleção)."""
    v = vendas_janela.merge(produtos[["cod_produto", "colecao", "id_colecao"]], on="cod_produto")
    saida = []
    for (colecao, idc), g in v.groupby(["colecao", "id_colecao"], dropna=False):
        r = ranking_lojas(g, lojas)
        saida.append(r.assign(colecao=colecao, id_colecao=idc)[
            ["colecao", "id_colecao", "cnpj", "loja", "pecas", "posicao"]])
    return pd.concat(saida, ignore_index=True) if saida else pd.DataFrame(
        columns=["colecao", "id_colecao", "cnpj", "loja", "pecas", "posicao"])


def ranking_produtos(vendas_janela: pd.DataFrame, produtos: pd.DataFrame) -> pd.DataFrame:
    """Referências por peças vendidas na rede (inclui e-commerce), geral e dentro da coleção.
    Só ganha posição quem tem venda líquida > 0. Empate: maior faturamento, depois referência
    (mesma regra do ranking mensal, regras_ranking.top_mensal)."""
    v = (vendas_janela.merge(produtos[["cod_produto", "referencia"]], on="cod_produto")
         .groupby("referencia").agg(pecas=("quantidade", "sum"), faturamento=("valor_liquido", "sum")))
    refs = produtos.groupby("referencia").agg(colecao=("colecao", "first"), id_colecao=("id_colecao", "max"))
    r = refs.join(v).fillna({"pecas": 0, "faturamento": 0}).reset_index()
    ordem = ["pecas", "faturamento", "referencia"]
    asc = [False, False, True]
    r = r.sort_values(ordem, ascending=asc).reset_index(drop=True)
    com_venda = r["pecas"] > 0
    r["pos_geral"] = pd.Series(np.where(com_venda, com_venda.cumsum(), np.nan)).astype("Int64")
    r["pos_colecao"] = (r[com_venda].groupby("colecao").cumcount() + 1).reindex(r.index).astype("Int64")
    return r


# ---------------------------------------------------------------------------
# Trânsito, dados ruins e bloqueios
# ---------------------------------------------------------------------------
def pendencias_transferencia(transf: pd.DataFrame, data_ref: dt.date,
                             dias_transito: int) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Separa as transferências enviadas e ainda sem (toda a) entrada no destino em:
    - em trânsito (saída há até N dias): a quantidade pendente conta como estoque do destino;
    - sem par (saída há mais de N dias, ou destino desconhecido): dados ruins, SKU bloqueado nas duas pontas.
    """
    t = transf.copy()
    t["pendente"] = t["qtd_saida"] - t["qtd_entrada"]
    t = t[(t["pendente"] > 0) & t["data_saida"].notna()]
    dias = (pd.Timestamp(data_ref) - t["data_saida"]).dt.days
    transito = t[(dias <= dias_transito) & t["cnpj_destino"].notna()]
    sem_par = t.drop(transito.index).assign(dias_desde_saida=dias)
    transito = (transito.groupby(["cnpj_destino", "cod_produto"], as_index=False)["pendente"].sum()
                .rename(columns={"cnpj_destino": "cnpj", "pendente": "transito"}))
    return transito, sem_par.reset_index(drop=True)


def estado_sku(estoque: pd.DataFrame, transito: pd.DataFrame, sem_par: pd.DataFrame) -> pd.DataFrame:
    """SKU x loja: saldo, trânsito, bloqueio (saldo negativo ou transferência sem par) e saldo transferível."""
    e = estoque.groupby(["cnpj", "cod_produto"], as_index=False).agg(
        estoque=("estoque", "sum"), custo_medio=("custo_medio", "max"), preco_venda=("preco_venda", "max"))
    s = e.merge(transito, on=["cnpj", "cod_produto"], how="outer")
    s[["estoque", "transito"]] = s[["estoque", "transito"]].fillna(0)
    bloq = pd.concat([sem_par[["cnpj_origem", "cod_produto"]].set_axis(["cnpj", "cod_produto"], axis=1),
                      sem_par[["cnpj_destino", "cod_produto"]].set_axis(["cnpj", "cod_produto"], axis=1)])
    bloq = bloq.dropna().drop_duplicates().assign(sem_par=True)
    s = s.merge(bloq, on=["cnpj", "cod_produto"], how="left")
    s["sem_par"] = s["sem_par"].fillna(False).astype(bool)
    s["negativo"] = s["estoque"] < 0
    s["bloqueado"] = s["negativo"] | s["sem_par"]
    s["estoque_pos"] = s["estoque"].clip(lower=0)
    s["estoque_cob"] = s["estoque_pos"] + s["transito"]          # base da Cobertura
    s["transferivel"] = np.where(s["bloqueado"], 0, s["estoque_pos"])
    return s


def referencias_novas(entradas: pd.DataFrame, produtos: pd.DataFrame, data_ref: dt.date,
                      dias_nova: int) -> set[str]:
    """Referências cuja primeira entrada na rede (qualquer origem) foi há menos de N dias."""
    e = entradas.merge(produtos[["cod_produto", "referencia"]], on="cod_produto")
    primeira = e.groupby("referencia")["data"].min()
    dias = (pd.Timestamp(data_ref) - primeira).dt.days
    return set(dias[dias < dias_nova].index)


def bloqueios_vai_e_volta(transf: pd.DataFrame, produtos: pd.DataFrame, data_ref: dt.date,
                          dias: int) -> pd.DataFrame:
    """Envios da janela anti vai-e-volta: referencia, cnpj_origem (quem enviou), cnpj_destino."""
    t = transf[transf["data_saida"].notna() & (transf["qtd_saida"] > 0) & transf["cnpj_destino"].notna()]
    t = t[t["data_saida"] >= inicio_janela(data_ref, dias)]
    t = t.merge(produtos[["cod_produto", "referencia"]], on="cod_produto")
    return t[["referencia", "cnpj_origem", "cnpj_destino"]].drop_duplicates().reset_index(drop=True)


def bloqueado_vai_e_volta(envios: pd.DataFrame, referencia: str, origem: str, destino: str,
                          escopo: str = "par") -> bool:
    """R5: não propor a referência de `origem` para `destino` se o destino a enviou no período
    (escopo 'par': só se enviou para essa origem; 'loja': para qualquer loja)."""
    m = (envios["referencia"] == referencia) & (envios["cnpj_origem"] == destino)
    if escopo == "par":
        m &= envios["cnpj_destino"] == origem
    return bool(m.any())


# ---------------------------------------------------------------------------
# Referência x loja: demanda, Cobertura e classificação
# ---------------------------------------------------------------------------
def estado_referencia(sku: pd.DataFrame, vendas: pd.DataFrame, entradas: pd.DataFrame,
                      produtos: pd.DataFrame, lojas: pd.DataFrame, rank_lojas: pd.DataFrame,
                      data_ref: dt.date, p: Parametros, novas: set[str]) -> pd.DataFrame:
    """Uma linha por referência x loja (todas as lojas, Matriz inclusive) com demanda, Cobertura,
    tipo (doadora/receptora/neutra), oferta e necessidade."""
    ref_de = produtos.set_index("cod_produto")["referencia"]
    ref_ts = pd.Timestamp(data_ref)
    jan = vendas_na_janela(vendas, data_ref, p.janela_venda_dias)

    est = (sku.assign(referencia=sku["cod_produto"].map(ref_de)).dropna(subset=["referencia"])
           .groupby(["referencia", "cnpj"])[["estoque_pos", "transito", "estoque_cob", "transferivel"]].sum())
    v30 = (jan.assign(referencia=jan["cod_produto"].map(ref_de))
           .groupby(["referencia", "cnpj"]).agg(pecas30=("quantidade", "sum"), fat30=("valor_liquido", "sum")))
    ult = (vendas[vendas["tipo_movimento"] == "Venda"].assign(referencia=lambda d: d["cod_produto"].map(ref_de))
           .groupby(["referencia", "cnpj"])["data"].max().rename("ultima_venda"))
    ent = entradas.assign(referencia=entradas["cod_produto"].map(ref_de))
    prim = (ent.sort_values("data").groupby(["referencia", "cnpj"])
            .agg(primeira_entrada=("data", "first"), origem_primeira=("origem", "first")))
    receb = (ent[ent["origem"].isin(ORIGENS_RECEBIMENTO)].groupby(["referencia", "cnpj"])["data"].max()
             .rename("ultimo_recebimento"))

    # grade: referências com estoque ou venda na janela, em todas as lojas
    refs = sorted(set(est.index.get_level_values(0)[est["estoque_cob"].gt(0).to_numpy()])
                  | set(v30.index.get_level_values(0)))
    grade = pd.MultiIndex.from_product([refs, lojas["cnpj"].tolist()], names=["referencia", "cnpj"])
    r = (pd.DataFrame(index=grade).join(est).join(v30).join(ult).join(prim).join(receb)
         .reset_index())
    num = ["estoque_pos", "transito", "estoque_cob", "transferivel", "pecas30", "fat30"]
    r[num] = r[num].fillna(0)
    r = r.merge(lojas[["cnpj", "loja", "fisica", "codigo_loja"]], on="cnpj")
    r = r.merge(rank_lojas[["cnpj", "posicao", "participacao"]], on="cnpj", how="left")

    # demanda (B): real = peças da janela / janela; estimada só para loja física sem estoque e sem venda
    jd = p.janela_venda_dias
    r["demanda_real"] = r["pecas30"].clip(lower=0) / jd
    rede = r[r["fisica"]].groupby("referencia")["demanda_real"].sum().rename("demanda_rede_fisica")
    r = r.join(rede, on="referencia")
    estimar = r["fisica"] & (r["estoque_cob"] <= 0) & (r["demanda_real"] <= 0)
    r["demanda_estimada"] = estimar & (r["demanda_rede_fisica"] * r["participacao"].fillna(0) > 0)
    r["demanda"] = np.where(r["demanda_estimada"], r["demanda_rede_fisica"] * r["participacao"].fillna(0),
                            r["demanda_real"])
    r["cobertura"] = cobertura(r["estoque_cob"], r["demanda"])

    # peça parada (B): estoque > 0 e sem venda na loja há mais de N dias (sem venda nunca: desde a 1ª entrada)
    desde = r["ultima_venda"].fillna(r["primeira_entrada"])
    r["dias_sem_venda"] = (ref_ts - desde).dt.days
    r["parada"] = (r["estoque_pos"] > 0) & (r["dias_sem_venda"].isna() | (r["dias_sem_venda"] > p.dias_peca_parada))
    r["idade_estoque"] = (ref_ts - r["primeira_entrada"]).dt.days
    r["entrada_implantacao"] = r["origem_primeira"].eq("Implantação")
    r["recem_recebida"] = r["fisica"] & ((ref_ts - r["ultimo_recebimento"]).dt.days < p.dias_recem_recebida)
    r["nova"] = r["referencia"].isin(novas)

    tipo, oferta, necessidade = [], [], []
    for x in r.itertuples(index=False):
        t, o, n = classificar(x, p)
        tipo.append(t)
        oferta.append(o)
        necessidade.append(n)
    r["tipo"], r["oferta"], r["necessidade"] = tipo, oferta, necessidade
    return r


def cobertura(estoque, demanda):
    """Cobertura (dias) = estoque / demanda diária. Sem demanda: inf com estoque, 0 sem estoque."""
    estoque = np.asarray(estoque, dtype=float)
    demanda = np.asarray(demanda, dtype=float)
    with np.errstate(divide="ignore", invalid="ignore"):
        c = np.where(demanda > 0, estoque / np.where(demanda > 0, demanda, 1), np.where(estoque > 0, np.inf, 0.0))
    return c


def classificar(x, p: Parametros) -> tuple[str, int, int]:
    """(tipo, oferta em peças, necessidade em peças) de uma referência x loja.

    Doadora (B): Cobertura > excesso OU peça parada. Receptora: loja física, Cobertura < baixa
    (inclui zerada) e com demanda. Matriz: estoque central (R1a), cede todo o saldo transferível.
    R5: referência nova não mexe; loja física que recebeu a referência há pouco não cede.
    """
    if x.nova:
        return NOVA, 0, 0
    if not x.fisica:
        if p.matriz_cede_tudo and x.transferivel > 0:
            return CENTRAL, int(x.transferivel), 0
        if not p.matriz_cede_tudo and x.transferivel > 0 and (x.parada or x.cobertura > p.cobertura_excesso_dias):
            sobra = x.transferivel if x.parada else math.floor(x.estoque_cob - p.cobertura_alvo_dias * x.demanda)
            return CENTRAL, int(max(0, min(x.transferivel, sobra))), 0
        return NEUTRA, 0, 0
    if x.transferivel > 0 and not x.recem_recebida:
        if x.parada:
            return PARADA, int(x.transferivel), 0
        if x.cobertura > p.cobertura_excesso_dias:
            sobra = math.floor(x.estoque_cob - p.cobertura_alvo_dias * x.demanda)
            o = int(max(0, min(x.transferivel, sobra)))
            return (EXCESSO, o, 0) if o > 0 else (NEUTRA, 0, 0)
    if x.cobertura < p.cobertura_baixa_dias and x.demanda > 0:
        n = arred(p.cobertura_alvo_dias * x.demanda - x.estoque_cob)
        return (RECEPTORA, 0, n) if n > 0 else (NEUTRA, 0, 0)
    return NEUTRA, 0, 0
