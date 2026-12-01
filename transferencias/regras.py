"""Regras da proposta de transferência (Anexo T1 v3.1, seções B e C), como funções puras.

A decisão é por SKU (referência x cor x tamanho) e olha só quanto existe do SKU na origem (O) e no destino (D),
os dois com as peças em trânsito já enviadas. Não se usa Cobertura em nenhuma regra.
"""
import datetime as dt
import numpy as np
import pandas as pd

from .config import Parametros

ORIGENS_RECEBIMENTO = {"Transferência", "Compra"}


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
    s["atual"] = s["estoque_pos"] + s["transito"]                # O / D: saldo + peças em trânsito para a loja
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
    """C3: não propor a referência de `origem` para `destino` se o destino a enviou no período
    (escopo 'par': só se enviou para essa origem; 'loja': para qualquer loja)."""
    m = (envios["referencia"] == referencia) & (envios["cnpj_origem"] == destino)
    if escopo == "par":
        m &= envios["cnpj_destino"] == origem
    return bool(m.any())


def recem_recebidas(entradas: pd.DataFrame, produtos: pd.DataFrame, lojas: pd.DataFrame, data_ref: dt.date,
                    dias: int) -> set[tuple[str, str]]:
    """L4: (referencia, cnpj) de loja física que recebeu a referência (transferência ou compra) há menos de N dias.
    Não vale para a Matriz, que recebe as compras para distribuir."""
    fis = set(lojas.loc[lojas["fisica"], "cnpj"])
    e = entradas[entradas["origem"].isin(ORIGENS_RECEBIMENTO) & entradas["cnpj"].isin(fis)]
    e = e.merge(produtos[["cod_produto", "referencia"]], on="cod_produto")
    e = e[(pd.Timestamp(data_ref) - e["data"]).dt.days < dias]
    return set(zip(e["referencia"], e["cnpj"]))


def teto_venda(vendas_sku_30d) -> np.ndarray:
    """Teto de venda: o destino não fica com mais peças do SKU do que vendeu nos 30 dias (mínimo 1)."""
    return np.maximum(np.floor(np.asarray(vendas_sku_30d, dtype=float)), 1).astype(int)


def tabela_sku(sku: pd.DataFrame, vendas_janela: pd.DataFrame, produtos: pd.DataFrame, lojas: pd.DataFrame,
               rank_lojas: pd.DataFrame, novas: set[str], recem: set[tuple[str, str]]) -> pd.DataFrame:
    """SKU x loja com tudo o que a decisão usa: O/D (atual), saldo que pode sair (transferivel), vendas 30d do SKU
    e da referência, Teto de venda, posição da loja no ranking e os bloqueios (nova, recém-recebida, dado ruim).
    Entram os SKUs com estoque, trânsito ou venda na janela, em todas as lojas."""
    ref_de = produtos.set_index("cod_produto")["referencia"]
    v = vendas_janela.groupby(["cnpj", "cod_produto"], as_index=False)["quantidade"].sum().rename(
        columns={"quantidade": "v30_sku"})
    t = sku.merge(v, on=["cnpj", "cod_produto"], how="outer")
    for c in ("estoque", "transito", "estoque_pos", "atual", "transferivel", "v30_sku"):
        t[c] = t[c].fillna(0)
    for c in ("sem_par", "negativo", "bloqueado"):
        t[c] = t[c].fillna(False).astype(bool)
    t["referencia"] = t["cod_produto"].map(ref_de)
    t = t.dropna(subset=["referencia"])
    t = t[(t["atual"] > 0) | (t["v30_sku"] != 0) | t["bloqueado"]]
    ref = t.groupby(["referencia", "cnpj"]).agg(est_ref=("estoque_pos", "sum"), v30_ref=("v30_sku", "sum"))
    t = t.join(ref, on=["referencia", "cnpj"])
    t = t.merge(lojas[["cnpj", "loja", "fisica", "codigo_loja"]], on="cnpj")
    t = t.merge(rank_lojas[["cnpj", "posicao"]], on="cnpj", how="left")
    t["vende"] = t["v30_sku"] >= 1                                   # C1: vendeu pelo menos 1 peça do SKU
    t["teto"] = teto_venda(t["v30_sku"].clip(lower=0))
    t["nova"] = t["referencia"].isin(novas)
    t["recem_recebida"] = [k in recem for k in zip(t["referencia"], t["cnpj"])]
    for c in ("atual", "transferivel", "estoque_pos", "transito"):
        t[c] = t[c].astype(int)
    return t.reset_index(drop=True)
