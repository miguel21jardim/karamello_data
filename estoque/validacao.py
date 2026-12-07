"""Etapa 3: validação do saldo reconstruído.

- saldo final reconstruído x saldo atual do Microvix (LinxProdutosDetalhes -> curated/fato_estoque)
- saldo reconstruído x inventário (LinxProdutosInventario, se ingerida) e ajustes de balanço
- saldo negativo ao longo do histórico
- pareamento das transferências entre filiais (saída na origem x entrada no destino)
- vendas do livro-razão x fato_vendas (os relatórios atuais)
"""
import pandas as pd

from . import config as C


# ---------------------------------------------------------------------------
# Saldo final x saldo atual
# ---------------------------------------------------------------------------
def comparar_saldo_atual(saldo: pd.DataFrame, mov: pd.DataFrame, estoque_atual: pd.DataFrame,
                         transf: pd.DataFrame) -> pd.DataFrame:
    """Uma linha por CNPJ x SKU com saldo reconstruído, saldo do Microvix, diferença e hipóteses."""
    ultimo = (saldo.sort_values("data").groupby(["cnpj", "cod_produto"], as_index=False)
              .last()[["cnpj", "cod_produto", "saldo_fechamento"]]
              .rename(columns={"saldo_fechamento": "saldo_reconstruido"}))
    atual = (estoque_atual.groupby(["cnpj", "cod_produto"], as_index=False)["estoque"].sum()
             .rename(columns={"estoque": "saldo_microvix"}))
    df = ultimo.merge(atual, on=["cnpj", "cod_produto"], how="outer")
    df["tem_movimento"] = df["saldo_reconstruido"].notna()
    df[["saldo_reconstruido", "saldo_microvix"]] = df[["saldo_reconstruido", "saldo_microvix"]].fillna(0)
    # sem movimento e sem estoque nos dois lados: não diz nada, fica de fora
    df = df[df["tem_movimento"] | (df["saldo_microvix"] != 0)].copy()
    df["diferenca"] = df["saldo_reconstruido"] - df["saldo_microvix"]
    df["bate"] = df["diferenca"].abs() < C.TOLERANCIA_QTD

    # sinais de cada SKU x loja que ajudam a explicar uma divergência
    flags = mov.assign(
        tem_reserva_aberta=mov["categoria_movimento"] == "reserva",
        tem_ajuste=mov["categoria_movimento"] == "ajuste",
        tem_transferencia=mov["categoria_movimento"].str.startswith("transferencia"),
        tem_neutro=mov["categoria_movimento"] == "neutro",
        tem_nota_substitutiva=mov["categoria_movimento"] == "nota_substitutiva",
    ).groupby(["cnpj", "cod_produto"])[["tem_reserva_aberta", "tem_ajuste", "tem_transferencia",
                                        "tem_neutro", "tem_nota_substitutiva"]].any()
    reserva_qtd = (mov[mov["categoria_movimento"] == "reserva"]
                   .groupby(["cnpj", "cod_produto"])["quantidade"].sum().rename("qtd_reservada"))
    sem_par = pd.concat([
        transf.loc[transf["situacao"] != "ok", ["cnpj_origem", "cod_produto"]]
              .rename(columns={"cnpj_origem": "cnpj"}),
        transf.loc[transf["situacao"] != "ok", ["cnpj_destino", "cod_produto"]]
              .rename(columns={"cnpj_destino": "cnpj"}),
    ]).dropna().drop_duplicates().assign(tem_transferencia_sem_par=True)
    negativo = (saldo[saldo["saldo_fechamento"] < 0].groupby(["cnpj", "cod_produto"]).size()
                .rename("dias_saldo_negativo"))

    df = (df.join(flags, on=["cnpj", "cod_produto"]).join(reserva_qtd, on=["cnpj", "cod_produto"])
            .merge(sem_par, on=["cnpj", "cod_produto"], how="left")
            .join(negativo, on=["cnpj", "cod_produto"]))
    for col in ["tem_reserva_aberta", "tem_ajuste", "tem_transferencia", "tem_neutro",
                "tem_nota_substitutiva", "tem_transferencia_sem_par"]:
        df[col] = df[col].astype("boolean").fillna(False).astype(bool)
    df["qtd_reservada"] = df["qtd_reservada"].fillna(0)
    df["dias_saldo_negativo"] = df["dias_saldo_negativo"].fillna(0).astype(int)
    # divergência que some quando somamos as lojas: o movimento foi registrado na loja "errada"
    soma_sku = df.loc[~df["bate"]].groupby("cod_produto")["diferenca"].agg(["sum", "size"])
    compensado = soma_sku[(soma_sku["size"] > 1) & (soma_sku["sum"].abs() < C.TOLERANCIA_QTD)].index
    df["compensada_em_outra_loja"] = ~df["bate"] & df["cod_produto"].isin(compensado)
    df["hipotese"] = df.apply(_hipotese, axis=1)
    return df.sort_values("diferenca", key=lambda s: -s.abs(), ignore_index=True)


def _hipotese(r) -> str:
    if r["bate"]:
        return ""
    h = []
    if not r["tem_movimento"]:
        h.append("estoque no Microvix sem nenhum movimento no histórico carregado")
    if r["tem_reserva_aberta"]:
        txt = f"reserva em aberto de {r['qtd_reservada']:g} pç (o Microvix desconta, a reconstrução não)"
        if abs(r["diferenca"] - r["qtd_reservada"]) < C.TOLERANCIA_QTD:
            txt += " - explica a diferença toda"
        h.append(txt)
    if r["compensada_em_outra_loja"]:
        h.append("diferença oposta em outra loja (soma zero na rede): movimento lançado na loja trocada")
    if r["tem_transferencia_sem_par"]:
        h.append("transferência sem o outro lado (em trânsito ou cancelada só de um lado)")
    if r["tem_neutro"]:
        h.append("tem movimento N (neutro) sem efeito no saldo")
    if r["tem_nota_substitutiva"]:
        h.append("tem nota substitutiva de CF (ignorada)")
    if r["saldo_microvix"] < 0:
        h.append("saldo negativo no próprio Microvix")
    if r["dias_saldo_negativo"] > 0:
        h.append(f"saldo reconstruído ficou negativo em {r['dias_saldo_negativo']} dia(s)")
    if r["tem_ajuste"] and not h:
        h.append("tem ajuste de estoque (balanço/acerto) - conferir no Microvix")
    return "; ".join(h) or "sem hipótese automática - conferir com conferir_referencia.py"


def resumo_comparacao(comp: pd.DataFrame, lojas: dict) -> tuple[pd.DataFrame, pd.DataFrame]:
    """(indicadores gerais, indicadores por loja)."""
    def ind(d):
        nz = d[(d["saldo_reconstruido"] != 0) | (d["saldo_microvix"] != 0)]
        return pd.Series({
            "skus_loja_comparados": len(d),
            "skus_loja_que_batem": int(d["bate"].sum()),
            "pct_batem": d["bate"].mean() if len(d) else None,
            "skus_loja_com_saldo": len(nz),
            "pct_batem_com_saldo": nz["bate"].mean() if len(nz) else None,
            "skus_loja_divergentes": int((~d["bate"]).sum()),
            "soma_diferencas_absolutas": d["diferenca"].abs().sum(),
            "diferenca_liquida": d["diferenca"].sum(),
            "pecas_saldo_microvix": d["saldo_microvix"].sum(),
            "pecas_saldo_reconstruido": d["saldo_reconstruido"].sum(),
            "pct_pecas_divergentes": (d["diferenca"].abs().sum() / d["saldo_microvix"].abs().sum()
                                      if d["saldo_microvix"].abs().sum() else None),
        })
    geral = ind(comp).rename("valor").reset_index().rename(columns={"index": "indicador"})
    por_loja = comp.groupby("cnpj").apply(ind, include_groups=False).reset_index()
    por_loja.insert(1, "loja", por_loja["cnpj"].map(lojas))
    return geral, por_loja


def hipoteses_divergencia(comp: pd.DataFrame) -> pd.DataFrame:
    """Quantas divergências caem em cada tipo de hipótese (um SKU pode cair em mais de uma)."""
    div = comp[~comp["bate"]]
    tipos = {
        "reserva em aberto": div["tem_reserva_aberta"],
        "reserva explica a diferença toda": (div["tem_reserva_aberta"] &
                                             ((div["diferenca"] - div["qtd_reservada"]).abs()
                                              < C.TOLERANCIA_QTD)),
        "diferença compensada em outra loja": div["compensada_em_outra_loja"],
        "transferência sem par": div["tem_transferencia_sem_par"],
        "teve transferência (com par)": div["tem_transferencia"] & ~div["tem_transferencia_sem_par"],
        "teve ajuste de estoque": div["tem_ajuste"],
        "movimento N (neutro)": div["tem_neutro"],
        "nota substitutiva (C)": div["tem_nota_substitutiva"],
        "saldo negativo no Microvix": div["saldo_microvix"] < 0,
        "saldo reconstruído negativo em algum dia": div["dias_saldo_negativo"] > 0,
        "sem movimento no histórico": ~div["tem_movimento"],
    }
    return pd.DataFrame([{"hipotese": k, "skus_loja": int(v.sum()),
                          "soma_diferencas_absolutas": div.loc[v, "diferenca"].abs().sum()}
                         for k, v in tipos.items()])


# ---------------------------------------------------------------------------
# Saldo negativo
# ---------------------------------------------------------------------------
def saldos_negativos(saldo: pd.DataFrame, comp: pd.DataFrame) -> pd.DataFrame:
    """Um registro por CNPJ x SKU que teve saldo < 0 em algum dia."""
    neg = saldo[saldo["saldo_fechamento"] < 0]
    if neg.empty:
        return pd.DataFrame(columns=["cnpj", "cod_produto", "dias_negativos", "primeiro_dia_negativo",
                                     "ultimo_dia_negativo", "saldo_minimo", "saldo_reconstruido_hoje",
                                     "saldo_microvix", "hipotese"])
    g = neg.groupby(["cnpj", "cod_produto"]).agg(
        dias_negativos=("data", "size"), primeiro_dia_negativo=("data", "min"),
        ultimo_dia_negativo=("data", "max"), saldo_minimo=("saldo_fechamento", "min")).reset_index()
    g = g.merge(comp[["cnpj", "cod_produto", "saldo_reconstruido", "saldo_microvix"]],
                on=["cnpj", "cod_produto"], how="left").rename(
        columns={"saldo_reconstruido": "saldo_reconstruido_hoje"})
    hoje = saldo["data"].max()

    def hip(r):
        if r["ultimo_dia_negativo"] < hoje:
            return "temporário: a saída foi lançada antes da entrada (ex.: venda antes de dar entrada na NF)"
        if r["saldo_microvix"] < 0:
            return "negativo até hoje, igual ao Microvix (vendeu sem estoque no sistema)"
        return "negativo até hoje e diferente do Microvix: movimento faltando ou regra de sinal"
    g["hipotese"] = g.apply(hip, axis=1)
    return g.sort_values(["saldo_minimo", "dias_negativos"], ascending=[True, False], ignore_index=True)


# ---------------------------------------------------------------------------
# Transferências entre filiais
# ---------------------------------------------------------------------------
def parear_transferencias(mov: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    """Casa a saída (origem) com a entrada (destino) de cada transferência entre filiais.

    No LinxMovimento a transferência não tem chave_nf. O documento + série é o mesmo nos dois lados e o
    codigo_cliente de cada lado é o código de cliente da OUTRA loja. O de-para código -> CNPJ é aprendido
    dos próprios dados (documento + série + produto que aparece como saída numa loja e entrada em outra).
    Devolve (tabela pareada, de-para código -> cnpj).
    """
    cols = ["cnpj", "codigo_cliente", "documento", "serie", "cod_produto", "quantidade", "data_movimento"]
    s = mov.loc[mov["categoria_movimento"] == "transferencia_saida", cols]
    e = mov.loc[mov["categoria_movimento"] == "transferencia_entrada", cols]
    j = s.merge(e, on=["documento", "serie", "cod_produto"], suffixes=("_s", "_e"))
    j = j[j["cnpj_s"] != j["cnpj_e"]]
    votos = pd.concat([
        j[["codigo_cliente_s", "cnpj_e"]].set_axis(["codigo", "cnpj"], axis=1),
        j[["codigo_cliente_e", "cnpj_s"]].set_axis(["codigo", "cnpj"], axis=1),
    ])
    depara = (votos.groupby(["codigo", "cnpj"]).size().sort_values(ascending=False).reset_index()
              .drop_duplicates("codigo").set_index("codigo")["cnpj"].to_dict())

    chave = ["cnpj_origem", "cnpj_destino", "documento", "serie", "cod_produto"]
    s_ag = (s.assign(cnpj_origem=s["cnpj"], cnpj_destino=s["codigo_cliente"].map(depara))
            .groupby(chave, dropna=False)
            .agg(qtd_saida=("quantidade", "sum"), data_saida=("data_movimento", "min")).reset_index())
    e_ag = (e.assign(cnpj_origem=e["codigo_cliente"].map(depara), cnpj_destino=e["cnpj"])
            .groupby(chave, dropna=False)
            .agg(qtd_entrada=("quantidade", "sum"), data_entrada=("data_movimento", "min")).reset_index())
    t = s_ag.merge(e_ag, on=chave, how="outer")
    t[["qtd_saida", "qtd_entrada"]] = t[["qtd_saida", "qtd_entrada"]].fillna(0)
    t["dias_em_transito"] = (t["data_entrada"] - t["data_saida"]).dt.days
    t["situacao"] = "ok"
    t.loc[(t["qtd_saida"] != t["qtd_entrada"]), "situacao"] = "quantidade diferente"
    t.loc[t["qtd_entrada"] == 0, "situacao"] = f"só saída há mais de {C.DIAS_TRANSITO} dias (entrada não lançada)"
    recente = t["data_saida"] > t["data_saida"].max() - pd.Timedelta(days=C.DIAS_TRANSITO)
    t.loc[(t["qtd_entrada"] == 0) & recente, "situacao"] = f"em trânsito (saída nos últimos {C.DIAS_TRANSITO} dias)"
    t.loc[t["qtd_saida"] == 0, "situacao"] = "só entrada (sem saída na origem)"
    return t.sort_values(["situacao", "data_saida"], ignore_index=True), depara


def resumo_transferencias(t: pd.DataFrame) -> pd.DataFrame:
    return (t.groupby("situacao").agg(itens=("cod_produto", "size"), documentos=("documento", "nunique"),
                                      pecas_saida=("qtd_saida", "sum"), pecas_entrada=("qtd_entrada", "sum"),
                                      dias_em_transito_max=("dias_em_transito", "max"))
            .reset_index())


# ---------------------------------------------------------------------------
# Inventário / balanço
# ---------------------------------------------------------------------------
def ajustes_de_balanco(mov: pd.DataFrame, saldo: pd.DataFrame, lojas: dict) -> pd.DataFrame:
    """Balanços (contagem física) depois da implantação: quanto o estoque físico divergia do sistema.

    Na falta da LinxProdutosInventario, o "Balanço do item" do Microvix é a melhor foto do estoque
    físico: ele lança a diferença entre a contagem e o saldo do sistema como ajuste (E ou S).
    """
    b = mov[(mov["categoria_movimento"] == "ajuste") & ~mov["eh_implantacao"] &
            (mov["obs"].fillna("").str.strip() == C.OBS_BALANCO)]
    if b.empty:
        return pd.DataFrame()
    g = b.groupby(["cnpj", "data_movimento"]).agg(
        skus_ajustados=("cod_produto", "nunique"),
        pecas_a_mais=("quantidade_com_sinal", lambda x: x[x > 0].sum()),
        pecas_a_menos=("quantidade_com_sinal", lambda x: -x[x < 0].sum()),
        ajuste_liquido=("quantidade_com_sinal", "sum")).reset_index()
    # estoque do sistema na véspera do balanço, para dar a escala
    vesp = []
    for _, r in g.iterrows():
        d = saldo[(saldo["cnpj"] == r["cnpj"]) & (saldo["data"] == r["data_movimento"] - pd.Timedelta(days=1))]
        vesp.append(d["saldo_fechamento"].clip(lower=0).sum())
    g["pecas_em_estoque_vespera"] = vesp
    g["pct_pecas_ajustadas"] = ((g["pecas_a_mais"] + g["pecas_a_menos"]) /
                                g["pecas_em_estoque_vespera"].where(g["pecas_em_estoque_vespera"] > 0))
    g.insert(1, "loja", g["cnpj"].map(lojas))
    return g.rename(columns={"data_movimento": "data_balanco"})


# ---------------------------------------------------------------------------
# Vendas do livro-razão x fato_vendas
# ---------------------------------------------------------------------------
def conferir_vendas(mov: pd.DataFrame, fato_vendas: pd.DataFrame) -> pd.DataFrame:
    # mesma regra das vendas_liquidas: vendas − devoluções − trocas
    v = mov[mov["categoria_movimento"].isin(["venda", "devolucao_cliente", "troca_cliente"])]
    a = (v.assign(mes=v["data_documento"].astype("datetime64[ns]").dt.strftime("%Y-%m"))
         .groupby(["cnpj", "mes"])["quantidade_com_sinal"].sum().mul(-1).rename("vendas_liquidas_razao"))
    fv = fato_vendas.assign(mes=pd.to_datetime(fato_vendas["data"]).dt.strftime("%Y-%m"))
    b = fv.groupby(["cnpj", "mes"])["quantidade"].sum().rename("vendas_liquidas_fato_vendas")
    df = pd.concat([a, b], axis=1).fillna(0).reset_index()
    df["diferenca"] = df["vendas_liquidas_razao"] - df["vendas_liquidas_fato_vendas"]
    return df.sort_values(["mes", "cnpj"], ignore_index=True)
