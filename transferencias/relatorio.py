"""Montagem das tabelas da entrega (Anexo seção E) e dos critérios de aceite (seção G).

Recebe a base e o resultado da alocação e devolve DataFrames prontos, com os nomes de coluna finais.
Não escreve arquivo (isso fica em saida_excel.py / saida_pdf.py).
"""
import datetime as dt
from dataclasses import dataclass, field

import numpy as np
import pandas as pd

from . import regras as R
from .alocacao import Resultado
from .base import Base
from .config import Parametros

MOTIVOS = ["ruptura", "peça parada", "excesso"]
TIPO_ORIGEM = {R.CENTRAL: "Matriz (estoque central)", R.PARADA: "Peça parada", R.EXCESSO: "Excesso"}
REGRA_ORIGEM = {R.CENTRAL: "R1a Matriz", R.PARADA: "R1b peça parada (cede tudo)",
                R.EXCESSO: "R1c excesso (cede o que passa do alvo)"}


@dataclass
class Entrega:
    data_ref: dt.date
    colecao_atual: str
    resumo: dict                         # blocos do Resumo
    proposta: pd.DataFrame
    separacao: pd.DataFrame
    sobras: pd.DataFrame
    falta: pd.DataFrame
    ranking_produtos: pd.DataFrame
    dados_ruins: pd.DataFrame
    notas: pd.DataFrame
    conferencias: pd.DataFrame
    parametros: pd.DataFrame
    destaque_implantacao: dict = field(default_factory=dict)   # aba -> máscara booleana (idade com implantação)


def _cob(x):
    """Cobertura para exibir: inf (estoque sem venda) vira vazio."""
    x = pd.to_numeric(pd.Series(list(x) if not isinstance(x, pd.Series) else x), errors="coerce").astype(float)
    return x.where(np.isfinite(x)).round(1).to_numpy()


def _sim(m):
    return np.where(m, "Sim", "Não")


def nome_produto(produtos: pd.DataFrame) -> pd.Series:
    """Nome da referência: prefixo comum aos nomes dos SKUs (mesma ideia do gold.py)."""
    def base(nomes):
        nomes = [n for n in nomes if isinstance(n, str) and n]
        if not nomes:
            return None
        pref = nomes[0]
        for n in nomes[1:]:
            while not n.startswith(pref):
                pref = pref[:-1]
        if any(len(n) > len(pref) and n[len(pref)] != " " for n in nomes):
            pref = pref[: pref.rfind(" ")] if " " in pref else ""
        return pref.strip() or nomes[0]
    return produtos.groupby("referencia")["nome"].apply(lambda s: base(list(s))).rename("produto")


def montar(b: Base, p: Parametros, estado: pd.DataFrame, sku: pd.DataFrame, res: Resultado,
           rank_lojas: pd.DataFrame, rank_lojas_col: pd.DataFrame, rank_prod: pd.DataFrame,
           sem_par: pd.DataFrame, novas: set, envios: pd.DataFrame, colecao_atual: str) -> Entrega:
    lojas = b.lojas.set_index("cnpj")["loja"]
    prod = b.produtos.set_index("cod_produto")
    nomes = nome_produto(b.produtos)
    jan = R.vendas_na_janela(b.vendas, b.data_ref, p.janela_venda_dias)
    v_sku = jan.groupby(["cnpj", "cod_produto"])["quantidade"].sum()
    e = estado.set_index(["referencia", "cnpj"])
    s = sku.set_index(["cnpj", "cod_produto"])
    rp = rank_prod.set_index("referencia")
    lin = res.linhas.copy()

    # ---------------- estado depois da proposta (referência x loja) ----------------
    saida = lin.groupby(["referencia", "cnpj_origem"])["pecas"].sum()
    entrada = lin.groupby(["referencia", "cnpj_destino"])["pecas"].sum()
    est = estado.copy()
    idx = list(zip(est["referencia"], est["cnpj"]))
    est["saida"] = [saida.get(k, 0) for k in idx]
    est["entrada"] = [entrada.get(k, 0) for k in idx]
    est["estoque_depois"] = est["estoque_cob"] - est["saida"] + est["entrada"]
    est["cobertura_depois"] = R.cobertura(est["estoque_depois"], est["demanda"])
    ed = est.set_index(["referencia", "cnpj"])

    # ---------------- Proposta ----------------
    if len(lin):
        lin["Loja de origem"] = lin["cnpj_origem"].map(lojas)
        lin["Loja de destino"] = lin["cnpj_destino"].map(lojas)
        lin = lin.join(prod[["cor", "tamanho", "ordem_tamanho", "colecao", "categoria"]], on="cod_produto")
        lin["Produto"] = lin["referencia"].map(nomes)
        o = list(zip(lin["referencia"], lin["cnpj_origem"]))
        d = list(zip(lin["referencia"], lin["cnpj_destino"]))
        so = list(zip(lin["cnpj_origem"], lin["cod_produto"]))
        sd = list(zip(lin["cnpj_destino"], lin["cod_produto"]))
        get_s = lambda k, c: s[c].get(k, 0)                       # noqa: E731
        lin["est_o_sku"] = [get_s(k, "estoque_pos") for k in so]
        lin["est_d_sku"] = [get_s(k, "estoque_pos") for k in sd]
        lin["cob_d_sku"] = [get_s(k, "estoque_cob") for k in sd]
        lin["tra_d_ref"] = [ed["transito"].get(k, 0) for k in d]
        lin["est_o_ref"] = [ed["estoque_pos"].get(k, 0) for k in o]
        lin["est_d_ref"] = [ed["estoque_pos"].get(k, 0) for k in d]
        lin["v_o_sku"] = [v_sku.get(k, 0) for k in so]
        lin["v_d_sku"] = [v_sku.get(k, 0) for k in sd]
        lin["v_o_ref"] = [ed["pecas30"].get(k, 0) for k in o]
        lin["v_d_ref"] = [ed["pecas30"].get(k, 0) for k in d]
        for lado, chaves in (("o", o), ("d", d)):
            lin[f"cob_{lado}_antes"] = _cob([ed["cobertura"].get(k) for k in chaves])
            lin[f"cob_{lado}_depois"] = _cob([ed["cobertura_depois"].get(k) for k in chaves])
        lin["dem_est"] = [bool(ed["demanda_estimada"].get(k, False)) for k in d]
        lin["parada_o"] = [bool(ed["parada"].get(k, False)) for k in o]
        lin["idade"] = [ed["idade_estoque"].get(k) for k in o]
        lin["implantacao"] = [bool(ed["entrada_implantacao"].get(k, False)) for k in o]
        lin["pos_geral"] = lin["referencia"].map(rp["pos_geral"])
        lin["pos_colecao"] = lin["referencia"].map(rp["pos_colecao"])
        # motivo (R8): ruptura = o destino não tinha o SKU (nem em trânsito); senão, o tipo da origem
        lin["Motivo"] = np.where(lin["cob_d_sku"] <= 0, "ruptura",
                                 np.where((lin["tipo_origem"] == R.PARADA) |
                                          ((lin["tipo_origem"] == R.CENTRAL) & lin["parada_o"]),
                                          "peça parada", "excesso"))
        lin["Regra aplicada"] = (lin["tipo_origem"].map(REGRA_ORIGEM) + " · R2/R3 destino até "
                                 + f"{p.cobertura_alvo_dias:g} dias"
                                 + np.where(lin["excecao_r4"], " · R4 exceção (peça parada na loja de cima)", "")
                                 + np.where(lin["dem_est"], " · demanda do destino estimada", ""))
        custo = [s["custo_medio"].get(k) for k in so]
        preco = [s["preco_venda"].get(k) for k in so]
        lin["custo"] = pd.to_numeric(pd.Series(custo, index=lin.index), errors="coerce") * lin["pecas"]
        lin["tabela"] = pd.to_numeric(pd.Series(preco, index=lin.index), errors="coerce") * lin["pecas"]
        lin["mot_ord"] = lin["Motivo"].map({m: i for i, m in enumerate(MOTIVOS)})
        lin = lin.sort_values(["pos_geral", "mot_ord", "Loja de origem", "Loja de destino", "referencia",
                               "cor", "ordem_tamanho"], na_position="last").reset_index(drop=True)
    else:
        lin = lin.reindex(columns=list(lin.columns) + ["Loja de origem", "Loja de destino"])

    proposta = pd.DataFrame({
        "Loja de origem": lin.get("Loja de origem"), "Loja de destino": lin.get("Loja de destino"),
        "Referência": lin.get("referencia"), "Produto": lin.get("Produto"), "Cor": lin.get("cor"),
        "Tamanho": lin.get("tamanho"), "SKU": lin.get("cod_produto"), "Coleção": lin.get("colecao"),
        "Coleção atual": _sim(lin.get("colecao", pd.Series(dtype=str)) == colecao_atual),
        "Categoria": lin.get("categoria"),
        "Peças sugeridas": lin.get("pecas"),
        "Estoque origem (SKU)": lin.get("est_o_sku"), "Estoque destino (SKU)": lin.get("est_d_sku"),
        "Estoque origem (ref.)": lin.get("est_o_ref"), "Estoque destino (ref.)": lin.get("est_d_ref"),
        "Em trânsito p/ destino (ref.)": lin.get("tra_d_ref"),
        f"Vendas {p.janela_venda_dias}d origem (SKU)": lin.get("v_o_sku"),
        f"Vendas {p.janela_venda_dias}d destino (SKU)": lin.get("v_d_sku"),
        f"Vendas {p.janela_venda_dias}d origem (ref.)": lin.get("v_o_ref"),
        f"Vendas {p.janela_venda_dias}d destino (ref.)": lin.get("v_d_ref"),
        "Cobertura origem antes": lin.get("cob_o_antes"), "Cobertura origem depois": lin.get("cob_o_depois"),
        "Cobertura destino antes": lin.get("cob_d_antes"), "Cobertura destino depois": lin.get("cob_d_depois"),
        "Demanda do destino estimada": _sim(lin.get("dem_est", pd.Series(dtype=bool)).fillna(False).astype(bool)),
        "Posição no ranking (geral)": lin.get("pos_geral"), "Posição na coleção": lin.get("pos_colecao"),
        "Motivo": lin.get("Motivo"), "Tipo de origem": lin.get("tipo_origem", pd.Series(dtype=str)).map(TIPO_ORIGEM),
        "Idade do estoque na origem (dias)": lin.get("idade"),
        "Regra aplicada": lin.get("Regra aplicada"),
        "Valor a custo (R$)": lin.get("custo"), "Valor a preço de tabela (R$)": lin.get("tabela"),
    })
    impl_prop = lin.get("implantacao", pd.Series(dtype=bool)).fillna(False).astype(bool).reset_index(drop=True)

    # ---------------- Separação ----------------
    separacao = (proposta[["Loja de origem", "Loja de destino", "Referência", "Produto", "Cor", "Tamanho", "SKU",
                           "Peças sugeridas"]].assign(_o=lin.get("ordem_tamanho"))
                 .sort_values(["Loja de origem", "Loja de destino", "Referência", "Cor", "_o"])
                 .drop(columns="_o").rename(columns={"Peças sugeridas": "Quantidade", "Loja de destino": "Destino"})
                 .reset_index(drop=True))
    separacao.insert(len(separacao.columns), "Separado (✓)", "")

    # ---------------- Sobras (R6) ----------------
    so = res.sobra_sku.join(prod[["referencia", "cor", "tamanho", "ordem_tamanho", "colecao", "categoria"]],
                            on="cod_produto")
    ks = list(zip(so["cnpj"], so["cod_produto"]))
    kr = list(zip(so["referencia"], so["cnpj"]))
    so["custo"] = pd.to_numeric(pd.Series([s["custo_medio"].get(k) for k in ks], index=so.index), errors="coerce")
    so["preco"] = pd.to_numeric(pd.Series([s["preco_venda"].get(k) for k in ks], index=so.index), errors="coerce")
    so["implantacao"] = [bool(ed["entrada_implantacao"].get(k, False)) for k in kr]
    sobras = pd.DataFrame({
        "Loja": so["cnpj"].map(lojas), "Referência": so["referencia"], "Produto": so["referencia"].map(nomes),
        "Cor": so["cor"], "Tamanho": so["tamanho"], "SKU": so["cod_produto"], "Coleção": so["colecao"],
        "Coleção atual": _sim(so["colecao"] == colecao_atual), "Categoria": so["categoria"],
        "Peças paradas sem destino": so["sobra"],
        "Idade do estoque (dias)": [ed["idade_estoque"].get(k) for k in kr],
        "Dias sem venda na loja": [ed["dias_sem_venda"].get(k) for k in kr],
        "Cobertura da loja na ref.": _cob([ed["cobertura"].get(k) for k in kr]),
        "Valor a custo (R$)": so["custo"] * so["sobra"],
        "Valor a preço de tabela (R$)": so["preco"] * so["sobra"],
        "_ord": so["ordem_tamanho"], "_impl": so["implantacao"],
    }).sort_values(["Loja", "Idade do estoque (dias)", "Referência", "Cor", "_ord"],
                   ascending=[True, False, True, True, True]).reset_index(drop=True)
    impl_sobra = sobras.pop("_impl")
    sobras = sobras.drop(columns="_ord")

    # ---------------- Falta sem solução ----------------
    fa = res.falta[res.falta["falta"] > 0].copy()
    kf = list(zip(fa["referencia"], fa["cnpj"]))
    col_ref = b.produtos.groupby("referencia").agg(colecao=("colecao", "first"), categoria=("categoria", "first"))
    fa = fa.join(col_ref, on="referencia")
    falta = pd.DataFrame({
        "Loja": fa["cnpj"].map(lojas), "Referência": fa["referencia"], "Produto": fa["referencia"].map(nomes),
        "Coleção": fa["colecao"], "Coleção atual": _sim(fa["colecao"] == colecao_atual), "Categoria": fa["categoria"],
        "Posição no ranking (geral)": fa["referencia"].map(rp["pos_geral"]),
        "Estoque (ref.)": [ed["estoque_pos"].get(k, 0) for k in kf],
        "Em trânsito (ref.)": [ed["transito"].get(k, 0) for k in kf],
        f"Vendas {p.janela_venda_dias}d (ref.)": [ed["pecas30"].get(k, 0) for k in kf],
        "Demanda/dia": [round(float(ed["demanda"].get(k, 0)), 3) for k in kf],
        "Demanda estimada": _sim([bool(ed["demanda_estimada"].get(k, False)) for k in kf]),
        "Cobertura antes": _cob([ed["cobertura"].get(k) for k in kf]),
        "Necessidade (peças)": fa["necessidade"], "Atendido (peças)": fa["atendido"], "Falta (peças)": fa["falta"],
        "Por que não foi atendida": [motivo_falta(estado, envios, ref, c, p) for ref, c in kf],
    }).sort_values(["Posição no ranking (geral)", "Loja"], na_position="last").reset_index(drop=True)

    # ---------------- Ranking de produtos ----------------
    ranking = ranking_produtos_tabela(b, rank_prod, estado, nomes, colecao_atual, p)

    # ---------------- Dados ruins ----------------
    ruins = dados_ruins(b, sku, sem_par, lojas, prod)

    # ---------------- Resumo ----------------
    resumo = montar_resumo(b, p, est, proposta, rank_lojas, rank_lojas_col, sobras, falta, colecao_atual, lojas)

    # ---------------- Conferências (seção G) e Notas ----------------
    conf = conferencias(b, p, estado, sku, lin, proposta, separacao, resumo, novas, envios, colecao_atual, lojas)
    notas = montar_notas(b, p, estado, res, proposta, sobras, colecao_atual, novas, sem_par, sku)
    return Entrega(b.data_ref, colecao_atual, resumo, proposta, separacao, sobras, falta, ranking, ruins, notas,
                   conf, pd.DataFrame(p.tabela(), columns=["Parâmetro", "Valor"]),
                   {"Proposta": impl_prop, "Sobras sem destino": impl_sobra.reset_index(drop=True)})


def motivo_falta(estado, envios, ref, cnpj, p) -> str:
    g = estado[estado["referencia"] == ref]
    doa = g[g["tipo"].isin([R.CENTRAL, R.PARADA, R.EXCESSO])]
    if doa.empty:
        return "nenhuma loja com sobra na referência"
    rec = g[g["cnpj"] == cnpj].iloc[0]
    acima = doa[doa["fisica"] & (doa["posicao"] < rec["posicao"]) &
                ~((doa["tipo"] == R.PARADA) & (rec["demanda_real"] > 0))]
    if len(acima) == len(doa):
        return "R4: só há sobra em loja acima no ranking"
    if all(R.bloqueado_vai_e_volta(envios, ref, d, cnpj, p.anti_vai_e_volta_escopo) for d in doa["cnpj"]):
        return "R5: só a loja que recebeu dela tem sobra (vai-e-volta)"
    return "sobra já usada por loja acima no ranking, insuficiente ou em SKU bloqueado"


def ranking_produtos_tabela(b, rank_prod, estado, nomes, colecao_atual, p) -> pd.DataFrame:
    r = rank_prod.copy()
    est_rede = estado.groupby("referencia")["estoque_pos"].sum()
    r["estoque"] = r["referencia"].map(est_rede).fillna(0)
    r = r[(r["pecas"] > 0) | (r["estoque"] > 0)]
    cat = b.produtos.groupby("referencia")["categoria"].first()
    out = pd.DataFrame({
        "Posição geral": r["pos_geral"], "Posição na coleção": r["pos_colecao"], "Referência": r["referencia"],
        "Produto": r["referencia"].map(nomes), "Coleção": r["colecao"],
        "Coleção atual": _sim(r["colecao"] == colecao_atual), "Categoria": r["referencia"].map(cat),
        f"Peças vendidas {p.janela_venda_dias}d (rede)": r["pecas"],
        f"Faturamento {p.janela_venda_dias}d (R$)": r["faturamento"], "Estoque na rede": r["estoque"]})
    pv = estado.pivot_table(index="referencia", columns="loja", values=["pecas30", "estoque_pos"], aggfunc="sum")
    ordem = b.lojas.sort_values("codigo_loja")["loja"].tolist()
    for loja in ordem:
        out[f"Vendas {loja}"] = r["referencia"].map(pv[("pecas30", loja)]).fillna(0).values if (
            ("pecas30", loja) in pv) else 0
    for loja in ordem:
        out[f"Estoque {loja}"] = r["referencia"].map(pv[("estoque_pos", loja)]).fillna(0).values if (
            ("estoque_pos", loja) in pv) else 0
    return out.reset_index(drop=True)


def dados_ruins(b, sku, sem_par, lojas, prod) -> pd.DataFrame:
    partes = []
    neg = sku[sku["negativo"]]
    partes.append(pd.DataFrame({
        "Tipo": "Saldo negativo", "Loja": neg["cnpj"].map(lojas), "Loja de destino": None,
        "SKU": neg["cod_produto"], "Quantidade": neg["estoque"], "Data": pd.NaT,
        "Detalhe": "saldo negativo no Microvix: SKU x loja fora da proposta (não corrigido)"}))
    partes.append(pd.DataFrame({
        "Tipo": "Transferência sem entrada no destino", "Loja": sem_par["cnpj_origem"].map(lojas),
        "Loja de destino": sem_par["cnpj_destino"].map(lojas).fillna("(destino desconhecido)"),
        "SKU": sem_par["cod_produto"], "Quantidade": sem_par["pendente"], "Data": sem_par["data_saida"],
        "Detalhe": "doc " + sem_par["documento"].astype(str) + "/" + sem_par["serie"].astype(str) + " · "
                   + sem_par["dias_desde_saida"].astype("Int64").astype(str) + " dias desde a saída; "
                   "SKU fora da proposta na origem e no destino"}))
    fc = b.fora_cadastro
    partes.append(pd.DataFrame({
        "Tipo": "Item fora do cadastro", "Loja": fc["cnpj"].map(lojas), "Loja de destino": None,
        "SKU": fc["cod_produto"], "Quantidade": fc["estoque"], "Data": pd.NaT,
        "Detalhe": "SKU com saldo e sem cadastro na dim_produto"}))
    d = pd.concat([x for x in partes if len(x)], ignore_index=True) if any(len(x) for x in partes) else partes[0]
    d = d.join(prod[["referencia", "cor", "tamanho"]], on="SKU").rename(
        columns={"referencia": "Referência", "cor": "Cor", "tamanho": "Tamanho"})
    return d[["Tipo", "Loja", "Loja de destino", "Referência", "Cor", "Tamanho", "SKU", "Quantidade", "Data",
              "Detalhe"]].sort_values(["Tipo", "Loja", "Referência"]).reset_index(drop=True)


def montar_resumo(b, p, est, proposta, rank_lojas, rank_lojas_col, sobras, falta, colecao_atual, lojas) -> dict:
    tot = int(proposta["Peças sugeridas"].sum()) if len(proposta) else 0
    atual = proposta[proposta["Coleção atual"] == "Sim"]
    kpis = pd.DataFrame([
        ("Data de referência (último dia com venda)", b.data_ref.strftime("%d/%m/%Y")),
        ("Janela de venda", f"{p.janela_venda_dias} dias ({R.inicio_janela(b.data_ref, p.janela_venda_dias):%d/%m} "
                            f"a {b.data_ref:%d/%m/%Y})"),
        ("Coleção atual", colecao_atual),
        ("Peças propostas", tot),
        ("Peças propostas · coleção atual", int(atual["Peças sugeridas"].sum())),
        ("Linhas (SKU x origem x destino)", len(proposta)),
        ("Referências movimentadas", proposta["Referência"].nunique()),
        ("Valor a custo (R$)", round(float(proposta["Valor a custo (R$)"].sum()), 2)),
        ("Valor a preço de tabela (R$)", round(float(proposta["Valor a preço de tabela (R$)"].sum()), 2)),
        ("Peças paradas sem destino (aba Sobras)", int(sobras["Peças paradas sem destino"].sum())),
        ("Peças em falta sem solução (aba Falta)", int(falta["Falta (peças)"].sum())),
    ], columns=["Indicador", "Valor"])

    # ranking de lojas: geral e por coleção
    rk = rank_lojas[["posicao", "loja", "pecas"]].rename(columns={
        "posicao": "Posição geral", "loja": "Loja", "pecas": f"Peças vendidas {p.janela_venda_dias}d"})
    for (colecao, _), g in rank_lojas_col.sort_values("id_colecao", ascending=False).groupby(
            ["colecao", "id_colecao"], sort=False):
        rk[f"Posição · {colecao}"] = rk["Loja"].map(g.set_index("loja")["posicao"])

    # rotas origem -> destino
    if len(proposta):
        rotas = (proposta.groupby(["Loja de origem", "Loja de destino"])
                 .agg(**{"Peças": ("Peças sugeridas", "sum"), "Referências": ("Referência", "nunique"),
                         "SKUs": ("SKU", "nunique"), "Valor a custo (R$)": ("Valor a custo (R$)", "sum")})
                 .reset_index().sort_values("Peças", ascending=False))
        matriz = proposta.pivot_table(index="Loja de origem", columns="Loja de destino", values="Peças sugeridas",
                                      aggfunc="sum", fill_value=0, margins=True, margins_name="Total")
        matriz = matriz.reset_index().rename(columns={"Loja de origem": "Origem \\ destino"})
    else:
        rotas = pd.DataFrame(columns=["Loja de origem", "Loja de destino", "Peças", "Referências", "SKUs",
                                      "Valor a custo (R$)"])
        matriz = pd.DataFrame()

    # Cobertura por loja antes x depois (todas as coleções; demanda real)
    g = est.groupby("cnpj").agg(antes=("estoque_cob", "sum"), saidas=("saida", "sum"),
                                entradas=("entrada", "sum"), depois=("estoque_depois", "sum"),
                                dem=("demanda_real", "sum"))
    g = g.join(b.lojas.set_index("cnpj")[["loja", "codigo_loja", "fisica"]]).join(
        rank_lojas.set_index("cnpj")["posicao"])
    g = g.sort_values(["posicao", "codigo_loja"], na_position="last")
    g["cob_antes"] = R.cobertura(g["antes"], g["dem"])
    g["cob_depois"] = R.cobertura(g["depois"], g["dem"])
    cob = pd.DataFrame({
        "Loja": g["loja"], "Posição": g["posicao"].astype("Int64"),
        "Estoque antes (com trânsito)": g["antes"], "Saídas": g["saidas"], "Entradas": g["entradas"],
        "Estoque depois": g["depois"], "Demanda/dia": g["dem"].round(2),
        "Cobertura antes (dias)": _cob(g["cob_antes"]), "Cobertura depois (dias)": _cob(g["cob_depois"]),
    }).reset_index(drop=True)

    # dispersão: referência x loja física com demanda
    alvo = p.cobertura_alvo_dias
    fis = est[est["fisica"] & (est["demanda"] > 0)]
    def faixa(c):
        c = np.asarray(c, dtype=float)
        return (np.mean(c < p.cobertura_baixa_dias), np.mean((c >= p.cobertura_baixa_dias) &
                (c <= p.cobertura_excesso_dias)), np.mean(c > p.cobertura_excesso_dias))
    fa, fd = faixa(fis["cobertura"]), faixa(fis["cobertura_depois"])
    cl = lambda c: np.clip(np.asarray(c, dtype=float), 0, 365)          # noqa: E731
    lojas_f = g[g["fisica"]]
    disp = pd.DataFrame([
        ("Desvio-padrão da Cobertura das lojas físicas (dias)", round(float(np.std(cl(lojas_f["cob_antes"]))), 1),
         round(float(np.std(cl(lojas_f["cob_depois"]))), 1)),
        (f"Distância média até o alvo de {alvo:g} dias, ref. x loja física com demanda (dias, teto 365)",
         round(float(np.mean(np.abs(cl(fis["cobertura"]) - alvo))), 1),
         round(float(np.mean(np.abs(cl(fis["cobertura_depois"]) - alvo))), 1)),
        (f"% ref. x loja abaixo de {p.cobertura_baixa_dias:g} dias", round(fa[0], 4), round(fd[0], 4)),
        (f"% ref. x loja entre {p.cobertura_baixa_dias:g} e {p.cobertura_excesso_dias:g} dias", round(fa[1], 4),
         round(fd[1], 4)),
        (f"% ref. x loja acima de {p.cobertura_excesso_dias:g} dias", round(fa[2], 4), round(fd[2], 4)),
    ], columns=["Medida", "Antes", "Depois"])
    return {"kpis": kpis, "ranking_lojas": rk, "rotas": rotas, "matriz": matriz, "cobertura": cob,
            "dispersao": disp}


def conferencias(b, p, estado, sku, lin, proposta, separacao, resumo, novas, envios, colecao_atual,
                 lojas) -> pd.DataFrame:
    linhas = []

    def add(criterio, resultado, ok):
        if isinstance(ok, (bool, np.bool_)):
            ok = "OK" if ok else "FALHA"
        linhas.append((criterio, resultado, ok))

    tp, ts = int(proposta["Peças sugeridas"].sum()), int(separacao["Quantidade"].sum())
    tr = int(resumo["rotas"]["Peças"].sum()) if len(resumo["rotas"]) else 0
    add("Soma de peças: Resumo = Proposta = Separação", f"Resumo {tr} · Proposta {tp} · Separação {ts}",
        tr == tp == ts)

    if len(lin):
        tirado = lin.groupby(["cnpj_origem", "cod_produto"])["pecas"].sum()
        saldo = sku.set_index(["cnpj", "cod_produto"])
        exced = [(k, q) for k, q in tirado.items() if q > saldo["transferivel"].get(k, 0)]
        neg = [(k, q) for k, q in tirado.items() if saldo["estoque"].get(k, 0) - q < 0]
        add("Nenhuma linha tira mais do que o saldo da origem", f"{len(exced)} SKU x origem acima do saldo",
            not exced)
        add("Nenhuma origem fica negativa", f"{len(neg)} SKU x origem negativos depois", not neg)

        e = estado.set_index(["referencia", "cnpj"])
        pos_o = lin["cnpj_origem"].map(b.lojas.set_index("cnpj")["fisica"])
        rk = e["posicao"]
        po = pd.Series([rk.get(k) for k in zip(lin["referencia"], lin["cnpj_origem"])], index=lin.index)
        pd_ = pd.Series([rk.get(k) for k in zip(lin["referencia"], lin["cnpj_destino"])], index=lin.index)
        dem_d = pd.Series([e["demanda_real"].get(k, 0) for k in zip(lin["referencia"], lin["cnpj_destino"])],
                          index=lin.index)
        viol4 = pos_o & (po < pd_) & ~((lin["tipo_origem"] == R.PARADA) & (dem_d > 0))
        add("R4: nenhuma peça desce no ranking (exceto peça parada para loja que vende)",
            f"{int(viol4.sum())} linha(s) violando; {int(lin['excecao_r4'].sum())} pela exceção", not viol4.any())

        bl = sku.set_index(["cnpj", "cod_produto"])["bloqueado"]
        v_nova = lin["referencia"].isin(novas).sum()
        v_bloq = sum(bool(bl.get(k, False)) for k in zip(lin["cnpj_origem"], lin["cod_produto"])) + \
            sum(bool(bl.get(k, False)) for k in zip(lin["cnpj_destino"], lin["cod_produto"]))
        v_rec = sum(bool(e["recem_recebida"].get(k, False)) for k in zip(lin["referencia"], lin["cnpj_origem"]))
        v_vv = sum(R.bloqueado_vai_e_volta(envios, r, o, d, p.anti_vai_e_volta_escopo)
                   for r, o, d in zip(lin["referencia"], lin["cnpj_origem"], lin["cnpj_destino"]))
        add("R5: peça nova, saldo negativo/sem par, recém-recebida, vai-e-volta",
            f"nova {v_nova} · bloqueado {v_bloq} · recém-recebida {v_rec} · vai-e-volta {v_vv}",
            v_nova + v_bloq + v_rec + v_vv == 0)

        est_mv = b.estoque.groupby(["cnpj", "cod_produto"])["estoque"].sum().clip(lower=0)
        dif = sum(est_mv.get(k, 0) != v for k, v in zip(zip(lin["cnpj_origem"], lin["cod_produto"]),
                                                          proposta["Estoque origem (SKU)"]))
        dif += sum(est_mv.get(k, 0) != v for k, v in zip(zip(lin["cnpj_destino"], lin["cod_produto"]),
                                                           proposta["Estoque destino (SKU)"]))
        add("Colunas de estoque batem com o saldo atual do Microvix (fato_estoque)",
            f"{dif} célula(s) diferente(s)", dif == 0)
    disp = resumo["dispersao"]
    a, d = disp.iloc[1]["Antes"], disp.iloc[1]["Depois"]
    add("Cobertura antes x depois: mais perto do alvo", f"distância média ao alvo {a} → {d} dias "
        f"(desvio-padrão entre lojas {disp.iloc[0]['Antes']} → {disp.iloc[0]['Depois']})", d <= a)

    # seção 5 do pedido
    conf = p.conferencia or {}
    tol = conf.get("tolerancia", 0.02)
    jan = R.vendas_na_janela(b.vendas, b.data_ref, p.janela_venda_dias)
    prod = b.produtos.set_index("cod_produto")["colecao"]
    nomes_loja = b.lojas.set_index("cnpj")["loja"]
    for escopo, filtro in (("colecao_atual", colecao_atual), ("todas_colecoes", None)):
        if escopo not in conf:
            continue
        v = jan if filtro is None else jan[jan["cod_produto"].map(prod) == filtro]
        e_ = b.estoque if filtro is None else b.estoque[b.estoque["cod_produto"].map(prod) == filtro]
        calc = {"vendas_30d": v.groupby("cnpj")["quantidade"].sum().rename(nomes_loja),
                "estoque": e_.assign(q=e_["estoque"].clip(lower=0)).groupby("cnpj")["q"].sum().rename(nomes_loja)}
        for med, esperado in conf[escopo].items():
            c = calc[med]
            fora = [f"{lj} {c.get(lj, 0):.0f}≠{x}" for lj, x in esperado.items()
                    if abs(c.get(lj, 0) - x) > tol * max(x, 1)]
            add(f"Seção 5 · {med} · {escopo.replace('_', ' ')} (tolerância {tol:.0%})",
                f"total {c.sum():.0f} (esperado {sum(esperado.values())})" + (f"; fora: {', '.join(fora)}" if fora
                                                                             else ""), not fora)
    faixa = conf.get("faixa_pecas_colecao_atual")
    if faixa:
        n = int(proposta.loc[proposta["Coleção atual"] == "Sim", "Peças sugeridas"].sum())
        dentro = faixa[0] <= n <= faixa[1]
        add(f"Ordem de grandeza: peças da coleção atual entre {faixa[0]} e {faixa[1]}", f"{n} peças",
            True if dentro else "EXPLICAR")
    add("Teste de mesa: 10 linhas escolhidas pelo Miguel (conferir_referencia.py)", "a fazer", "PENDENTE")
    return pd.DataFrame(linhas, columns=["Critério", "Resultado", "Status"])


def montar_notas(b, p, estado, res, proposta, sobras, colecao_atual, novas, sem_par, sku) -> pd.DataFrame:
    sem_custo = int(proposta["Valor a custo (R$)"].isna().sum() + sobras["Valor a custo (R$)"].isna().sum())
    sem_preco = int(proposta["Valor a preço de tabela (R$)"].isna().sum()
                    + sobras["Valor a preço de tabela (R$)"].isna().sum())
    n_tipo = estado.groupby("tipo").size()
    itens = [
        ("Pedido", "T1 v2 · Proposta de transferência entre lojas · formato padrão v3. A proposta é uma sugestão "
                   "para aprovação (Miguel e Diretora de Estilo); a baixa no Microvix fica com a operação."),
        ("Origem dos dados", f"Camada curated do pipeline: saldo atual do Microvix (fato_estoque), vendas líquidas "
                             f"(fato_vendas), entradas (fato_entradas) e livro-razão de movimentos "
                             f"(fato_movimento_estoque). Dados até {b.data_ref:%d/%m/%Y}."),
        ("Nível de cálculo", "Decisão na referência x loja (cores e tamanhos somados): a venda por SKU x loja é "
                             "esparsa demais. Um SKU sem venda numa loja onde a referência vende não faz da loja "
                             "doadora. Cor e tamanho só entram na escolha das peças: primeiro o SKU que o destino "
                             "não tem, depois o que ele tem menos; empate pelo SKU mais vendido na rede."),
        ("Demanda", f"Peças líquidas dos últimos {p.janela_venda_dias} dias ÷ {p.janela_venda_dias}. Loja física "
                    "sem estoque e sem venda na referência recebe a demanda estimada: demanda das lojas físicas "
                    "na referência × participação da loja nas vendas (o e-commerce fica fora da participação)."),
        ("Cobertura", "(estoque + em trânsito para a loja) ÷ demanda diária. Vazio = estoque sem venda na janela "
                      "(Cobertura infinita)."),
        ("Ranking de lojas", "Lojas físicas por peças vendidas na janela, todas as coleções. Matriz fora. "
                             "Recalculado a cada rodada."),
        ("Ranking de produtos", "Referências por peças vendidas na rede (inclui o e-commerce), geral e dentro da "
                                "coleção. Empate: faturamento, depois referência. Ordena a proposta (R8); não "
                                "decide se a transferência acontece."),
        ("Matriz", "Estoque central (R1a). Decisão de 30/11/2026: cede todo o saldo transferível, mesmo que o "
                   "e-commerce fique sem estoque. Reservas abertas já vêm descontadas do saldo do Microvix."),
        ("Peça parada", f"Estoque > 0 e referência sem venda na loja há mais de {p.dias_peca_parada} dias (sem "
                        "venda nunca: contado desde a primeira entrada na loja)."),
        ("Recém-recebida", f"Loja física que recebeu a referência (transferência ou compra) há menos de "
                           f"{p.dias_recem_recebida} dias não cede essa referência. Não vale para a Matriz, que "
                           "recebe as compras para distribuir."),
        ("Anti vai-e-volta", f"Escopo '{p.anti_vai_e_volta_escopo}': a referência não volta para a loja que a "
                             f"enviou nos últimos {p.dias_anti_vai_e_volta} dias"
                             + (" (só para quem enviou)." if p.anti_vai_e_volta_escopo == "par" else ".")),
        ("Em trânsito", f"Transferência enviada há até {p.dias_transito} dias sem entrada no destino conta como "
                        f"estoque do destino ({int(sku['transito'].sum())} peças hoje). Mais antiga vai para "
                        f"Dados ruins ({len(sem_par)} itens) e o SKU sai da proposta nas duas pontas."),
        ("Referências novas", f"{len(novas)} referência(s) com primeira entrada na rede há menos de "
                              f"{p.dias_peca_nova} dias ficaram de fora: {', '.join(sorted(novas)) or '—'}."),
        ("Classificação desta rodada", " · ".join(f"{k}: {v}" for k, v in n_tipo.items())
         + " (referência x loja)."),
        ("Pares barrados", " · ".join(f"{k}: {v}" for k, v in res.bloqueios.items())
         + " (doadora x receptora, antes de escolher as peças)."),
        ("Ordem de grandeza", "A estimativa do pedido (≈600 peças na coleção atual) foi feita por SKU x loja, "
                              "com 'SKU sem venda' como sobra. Aqui a regra é por referência, como pede a seção "
                              "B, e a R4 impede que o excesso das lojas de cima desça. Isso reduz o volume; o que "
                              "não foi atendido está na aba Falta sem solução, com o motivo."),
        ("Idade do estoque", "Dias desde a primeira entrada da referência na loja de origem. Em amarelo: a "
                             "primeira entrada é o saldo da implantação do Microvix (a idade real é maior)."),
        ("Valores", "Custo = custo médio do SKU na origem; preço de tabela = preço de venda atual do SKU na "
                    "origem (fato_estoque)." + (f" {sem_custo} linha(s) sem custo e {sem_preco} sem preço: "
                                                "valor em branco." if sem_custo or sem_preco else "")),
        ("Fora do escopo", "E-commerce como destino, frete, decisão de promoção das sobras (só a lista), "
                           "lançamento no Microvix. Candidatos a T2: retorno da execução e teste retroativo."),
    ]
    return pd.DataFrame(itens, columns=["Item", "Descrição"])
