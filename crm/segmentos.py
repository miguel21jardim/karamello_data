"""Etapa 3 do CRM: métricas de compra por cliente e segmento (regras aprovadas em 18/12/2026).

Compra = um documento (cupom) com ao menos uma venda. Valor = faturamento líquido do dicionário de métricas
(vendas − devoluções − trocas, da fato_vendas). Código 1 (consumidor final) não entra.

Segmento, testado nesta ordem (a primeira regra que vale):
    Fora do CRM        motivo_fora preenchido na dim_cliente (consumidor final, funcionária, coringa, opt-out)
    Revendedora        revendedora na dim_cliente
    VIP                valor na janela VIP entre os vip_pct maiores e última compra até dias_ativa
    Nova               1 compra no Microvix, sem compra anterior no Alterdata, até dias_nova
    Ativa              última compra até dias_ativa
    Em risco           até dias_em_risco
    Inativa            até dias_inativa
    Adormecida         acima de dias_inativa
    Sem compra         nenhuma compra no Microvix nem data de última compra no Alterdata
"""
import pandas as pd

ORDEM = ["VIP", "Nova", "Ativa", "Em risco", "Inativa", "Adormecida", "Revendedora", "Sem compra",
         "Fora do CRM"]
TAMANHO_SEM_GRADE = {"Único", "Sem tamanho", "(vazio)", "(sem tamanho)"}


def _top(df, chave, col, peso, n=1):
    """Os n valores de `col` com maior soma de `peso` por `chave` (empate: ordem alfabética), juntos por ', '."""
    g = df.groupby([chave, col], dropna=True)[peso].sum().reset_index()
    g = g[g[peso] > 0].sort_values([chave, peso, col], ascending=[True, False, True])
    return g.groupby(chave)[col].apply(lambda s: ", ".join(map(str, s.head(n))))


def metricas(vendas: pd.DataFrame, produtos: pd.DataFrame, lojas: pd.DataFrame, data_ref: pd.Timestamp,
             vip_janela_dias: int) -> pd.DataFrame:
    """vendas: fato_vendas (com cod_cliente). Uma linha por cliente com compra no Microvix."""
    v = vendas[vendas["cod_cliente"].notna() & (vendas["cod_cliente"] != 1)].copy()
    v["data"] = pd.to_datetime(v["data"])
    v = v.merge(produtos[["cod_produto", "tamanho", "categoria"]], on="cod_produto", how="left")
    v = v.merge(lojas[["cnpj", "loja", "codigo_loja"]], on="cnpj", how="left")
    venda = v[v["tipo_movimento"] == "Venda"]

    docs = (venda.groupby(["cod_cliente", "cnpj", "documento_id"])
            .agg(data=("data", "min"), cod_vendedor=("cod_vendedor", "first"), loja=("loja", "first"),
                 codigo_loja=("codigo_loja", "first"))
            .reset_index())
    g = docs.groupby("cod_cliente")
    m = pd.DataFrame({"compras": g.size(), "primeira_compra": g["data"].min(), "ultima_compra_mvx": g["data"].max()})
    m["valor_liquido"] = v.groupby("cod_cliente")["valor_liquido"].sum()
    ini_vip = data_ref - pd.Timedelta(days=vip_janela_dias - 1)
    m["valor_janela_vip"] = v[v["data"] >= ini_vip].groupby("cod_cliente")["valor_liquido"].sum()
    m["valor_janela_vip"] = m["valor_janela_vip"].fillna(0.0)
    m["pecas"] = venda.groupby("cod_cliente")["quantidade"].sum()
    m["ticket"] = (m["valor_liquido"] / m["compras"]).round(2)
    tab = (venda["quantidade"] * venda["preco_tabela"]).groupby(venda["cod_cliente"]).sum()
    m["pct_desconto"] = (1 - venda.groupby("cod_cliente")["valor_liquido"].sum() / tab).where(tab > 0).round(4)
    m["recorrente"] = m["compras"] >= 2

    # loja e vendedora principais: mais compras; empate, a mais recente
    def principal(col):
        x = (docs.groupby(["cod_cliente", col]).agg(n=("documento_id", "size"), ult=("data", "max"))
             .reset_index().sort_values(["cod_cliente", "n", "ult"], ascending=[True, False, False]))
        return x.drop_duplicates("cod_cliente").set_index("cod_cliente")[col]
    m["loja_principal"] = principal("loja")
    m["cod_vendedor_principal"] = principal("cod_vendedor").astype("Int64")
    m["canal"] = principal("codigo_loja").map(lambda c: "E-commerce" if c == 1 else "Loja física")
    com_grade = venda[~venda["tamanho"].isin(TAMANHO_SEM_GRADE)]
    m["tamanhos_preferidos"] = _top(com_grade, "cod_cliente", "tamanho", "quantidade", n=2)
    m["categorias_preferidas"] = _top(venda, "cod_cliente", "categoria", "valor_liquido", n=2)
    return m.reset_index()


def segmentar(dim: pd.DataFrame, met: pd.DataFrame, data_ref: pd.Timestamp, p) -> pd.DataFrame:
    """dim: dim_cliente. met: metricas(). Devolve dim + métricas + ultima_compra, dias_sem_compra e segmento."""
    s = dim.merge(met, on="cod_cliente", how="left")
    s["compras"] = s["compras"].fillna(0).astype(int)
    s["valor_janela_vip"] = s["valor_janela_vip"].fillna(0.0)
    s["ultima_compra"] = s[["ultima_compra_mvx", "ult_compra_alterdata"]].max(axis=1)
    s["dias_sem_compra"] = (data_ref - s["ultima_compra"]).dt.days.astype("Int64")
    dias = s["dias_sem_compra"].astype("float")  # NaN = sem compra registrada (comparações dão False)

    fora = s["motivo_fora"].notna()
    revenda = ~fora & s["revendedora"]
    no_crm = ~fora & ~revenda
    # corte VIP: entre as clientes do CRM com valor na janela
    base_vip = s.loc[no_crm & (s["valor_janela_vip"] > 0), "valor_janela_vip"]
    corte_vip = base_vip.quantile(1 - p.vip_pct) if len(base_vip) else float("inf")
    vip = no_crm & (s["valor_janela_vip"] >= corte_vip) & (s["valor_janela_vip"] > 0) & (dias <= p.dias_ativa)
    # Nova: a única compra é no Microvix e não há compra anterior registrada no Alterdata
    sem_hist_ant = s["ult_compra_alterdata"].isna()
    nova = no_crm & ~vip & (s["compras"] == 1) & sem_hist_ant & (dias <= p.dias_nova)

    seg = pd.Series("Sem compra", index=s.index, dtype="string")
    seg = seg.mask(dias > p.dias_inativa, "Adormecida")
    seg = seg.mask(dias <= p.dias_inativa, "Inativa")
    seg = seg.mask(dias <= p.dias_em_risco, "Em risco")
    seg = seg.mask(dias <= p.dias_ativa, "Ativa")
    seg = seg.mask(nova, "Nova").mask(vip, "VIP")
    seg = seg.mask(revenda, "Revendedora").mask(fora, "Fora do CRM")
    s["segmento"] = seg.fillna("Sem compra")
    s["segmento"] = pd.Categorical(s["segmento"], categories=ORDEM, ordered=True)
    s.attrs["corte_vip"] = float(corte_vip) if corte_vip != float("inf") else None
    return s
