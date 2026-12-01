"""Montagem das tabelas dos dois relatórios (Anexo T1 v3.1, seção G) e dos critérios de aceite (seção H).

Recebe a base, a tabela por SKU x loja e o resultado das duas alocações e devolve DataFrames prontos, com os
nomes de coluna finais. Não escreve arquivo (isso fica em saida_excel.py / saida_pdf.py).
Nenhuma coluna ou indicador de Cobertura (o critério de aceite confere os nomes de coluna de todas as tabelas).
"""
import datetime as dt
from dataclasses import dataclass

import numpy as np
import pandas as pd

from . import regras as R
from .alocacao import Resultado
from .base import Base
from .config import Parametros

LOJAS, MATRIZ = "lojas", "matriz"
TITULO = {LOJAS: "Loja → Loja", MATRIZ: "Matriz → Lojas"}


@dataclass
class Relatorio:
    chave: str                   # "lojas" | "matriz"
    titulo: str
    resumo: list                 # [(título do bloco, DataFrame)], o primeiro é "Indicadores"
    proposta: pd.DataFrame
    separacao: pd.DataFrame
    conferencias: pd.DataFrame
    barrados: dict

    @property
    def pecas(self) -> int:
        return int(self.proposta["Peças a transferir"].sum()) if len(self.proposta) else 0


@dataclass
class Entrega:
    data_ref: dt.date
    colecao_atual: str
    lojas: Relatorio
    matriz: Relatorio
    dados_ruins: pd.DataFrame
    notas: pd.DataFrame
    conferencias: pd.DataFrame   # critérios que olham os dois relatórios juntos
    reconciliacao: pd.DataFrame  # seção 5 do pedido, por loja
    parametros: pd.DataFrame
    matriz_estoque_real: bool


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


def _status(ok):
    if isinstance(ok, (bool, np.bool_)):
        return "OK" if ok else "FALHA"
    return ok


# ---------------------------------------------------------------------------
# Proposta e Separação
# ---------------------------------------------------------------------------
def _enriquecer(lin: pd.DataFrame, t: pd.DataFrame, b: Base, rank_prod: pd.DataFrame, nomes: pd.Series,
                depois: dict, antes_destino: dict | None) -> pd.DataFrame:
    """Junta nas linhas da alocação tudo o que a Proposta mostra (antes/depois, referência, vendas, ranking)."""
    lojas = b.lojas.set_index("cnpj")
    prod = b.produtos.set_index("cod_produto")
    ti = t.set_index(["cnpj", "cod_produto"])
    rp = rank_prod.set_index("referencia")
    lin = lin.copy()
    so = list(zip(lin["cnpj_origem"], lin["cod_produto"]))
    sd = list(zip(lin["cnpj_destino"], lin["cod_produto"]))
    g = lambda col, ks, pad=0: [ti[col].get(k, pad) for k in ks]          # noqa: E731
    lin["loja_o"] = lin["cnpj_origem"].map(lojas["loja"])
    lin["loja_d"] = lin["cnpj_destino"].map(lojas["loja"])
    lin["pos_loja_d"] = lin["cnpj_destino"].map(t.drop_duplicates("cnpj").set_index("cnpj")["posicao"])
    lin = lin.join(prod[["cor", "tamanho", "ordem_tamanho", "colecao", "categoria"]], on="cod_produto")
    lin["produto"] = lin["referencia"].map(nomes)
    lin["o_antes"] = g("atual", so)
    lin["o_transito"] = g("transito", so)
    lin["d_antes"] = [antes_destino.get(k, ti["atual"].get(k, 0)) for k in sd] if antes_destino is not None \
        else g("atual", sd)
    lin["d_transito"] = g("transito", sd)
    lin["o_depois"] = [depois.get(k, 0) for k in so]
    lin["d_depois"] = [depois.get(k, 0) for k in sd]
    lin["o_ref"] = g("est_ref", so)
    lin["d_ref"] = g("est_ref", sd)
    lin["v_o_sku"] = g("v30_sku", so)
    lin["v_d_sku"] = g("v30_sku", sd)
    lin["v_o_ref"] = g("v30_ref", so)
    lin["v_d_ref"] = g("v30_ref", sd)
    lin["teto_d"] = g("teto", sd, 1)
    lin["pos_geral"] = lin["referencia"].map(rp["pos_geral"])
    lin["pos_colecao"] = lin["referencia"].map(rp["pos_colecao"])
    custo = pd.to_numeric(pd.Series(g("custo_medio", so, np.nan), index=lin.index), errors="coerce")
    preco = pd.to_numeric(pd.Series(g("preco_venda", so, np.nan), index=lin.index), errors="coerce")
    lin["custo"] = custo * lin["pecas"]
    lin["tabela"] = preco * lin["pecas"]
    return lin


def proposta_lojas(lin: pd.DataFrame, p: Parametros, colecao_atual: str) -> pd.DataFrame:
    j = p.janela_venda_dias
    lin = lin.sort_values(["pos_geral", "pos_loja_d", "loja_o", "referencia", "cor", "ordem_tamanho"],
                          na_position="last").reset_index(drop=True)
    return pd.DataFrame({
        "Loja de origem": lin["loja_o"], "Loja de destino": lin["loja_d"], "Referência": lin["referencia"],
        "Produto": lin["produto"], "Cor": lin["cor"], "Tamanho": lin["tamanho"], "SKU": lin["cod_produto"],
        "Coleção": lin["colecao"], "Coleção atual": _sim(lin["colecao"] == colecao_atual),
        "Categoria": lin["categoria"],
        "Peças a transferir": lin["pecas"],
        "Origem antes (SKU)": lin["o_antes"], "Origem depois (SKU)": lin["o_depois"],
        "Destino antes (SKU)": lin["d_antes"], "Destino depois (SKU)": lin["d_depois"],
        "Em trânsito p/ origem (SKU)": lin["o_transito"], "Em trânsito p/ destino (SKU)": lin["d_transito"],
        "Estoque origem (ref.)": lin["o_ref"], "Estoque destino (ref.)": lin["d_ref"],
        f"Vendas {j}d origem (SKU)": lin["v_o_sku"], f"Vendas {j}d destino (SKU)": lin["v_d_sku"],
        f"Vendas {j}d origem (ref.)": lin["v_o_ref"], f"Vendas {j}d destino (ref.)": lin["v_d_ref"],
        "Teto de venda do destino (SKU)": lin["teto_d"],
        "Posição no ranking (geral)": lin["pos_geral"], "Posição na coleção": lin["pos_colecao"],
        "Valor a custo (R$)": lin["custo"], "Valor a preço de tabela (R$)": lin["tabela"],
        "_ordem_tamanho": lin["ordem_tamanho"],
    })


def proposta_matriz(lin: pd.DataFrame, p: Parametros, colecao_atual: str) -> pd.DataFrame:
    j = p.janela_venda_dias
    lin = lin.sort_values(["pos_geral", "pos_loja_d", "referencia", "cor", "ordem_tamanho"],
                          na_position="last").reset_index(drop=True)
    return pd.DataFrame({
        "Loja de destino": lin["loja_d"], "Referência": lin["referencia"], "Produto": lin["produto"],
        "Cor": lin["cor"], "Tamanho": lin["tamanho"], "SKU": lin["cod_produto"], "Coleção": lin["colecao"],
        "Coleção atual": _sim(lin["colecao"] == colecao_atual), "Categoria": lin["categoria"],
        "Peças a transferir": lin["pecas"],
        "Matriz antes (SKU)": lin["o_antes"], "Matriz depois (SKU)": lin["o_depois"],
        "Destino antes (SKU)": lin["d_antes"], "Destino depois (SKU)": lin["d_depois"],
        "Estoque Matriz (ref.)": lin["o_ref"], "Estoque destino (ref.)": lin["d_ref"],
        f"Vendas {j}d destino (SKU)": lin["v_d_sku"], f"Vendas {j}d destino (ref.)": lin["v_d_ref"],
        "Teto de venda do destino (SKU)": lin["teto_d"],
        "Posição no ranking (geral)": lin["pos_geral"], "Posição na coleção": lin["pos_colecao"],
        "Valor a custo (R$)": lin["custo"], "Valor a preço de tabela (R$)": lin["tabela"],
        "_ordem_tamanho": lin["ordem_tamanho"],
    })


def separacao(proposta: pd.DataFrame, por: list[str]) -> pd.DataFrame:
    cols = por + ["Referência", "Produto", "Cor", "Tamanho", "SKU", "Peças a transferir"]
    s = (proposta[cols + ["_ordem_tamanho"]].sort_values(por + ["Referência", "Cor", "_ordem_tamanho"])
         .drop(columns="_ordem_tamanho").rename(columns={"Peças a transferir": "Quantidade"})
         .reset_index(drop=True))
    s["Separado (✓)"] = ""
    return s


# ---------------------------------------------------------------------------
# Resumo
# ---------------------------------------------------------------------------
def _kpis(b, p, proposta, colecao_atual, extra=()) -> pd.DataFrame:
    tot = int(proposta["Peças a transferir"].sum()) if len(proposta) else 0
    atual = proposta[proposta["Coleção atual"] == "Sim"]
    return pd.DataFrame([
        ("Data de referência (último dia com venda)", b.data_ref.strftime("%d/%m/%Y")),
        ("Janela de venda", f"{p.janela_venda_dias} dias ({R.inicio_janela(b.data_ref, p.janela_venda_dias):%d/%m} "
                            f"a {b.data_ref:%d/%m/%Y})"),
        ("Coleção atual", colecao_atual),
        ("Peças propostas", tot),
        ("Peças propostas · coleção atual", int(atual["Peças a transferir"].sum())),
        ("Linhas", len(proposta)),
        ("Referências movimentadas", proposta["Referência"].nunique()),
        ("SKUs movimentados", proposta["SKU"].nunique()),
        ("Valor a custo (R$)", round(float(proposta["Valor a custo (R$)"].sum()), 2)),
        ("Valor a preço de tabela (R$)", round(float(proposta["Valor a preço de tabela (R$)"].sum()), 2)),
        *extra,
    ], columns=["Indicador", "Valor"])


def _agrupar(proposta, por) -> pd.DataFrame:
    if proposta.empty:
        return pd.DataFrame(columns=por + ["Peças", "Referências", "SKUs", "Valor a custo (R$)",
                                           "Valor a preço de tabela (R$)"])
    return (proposta.groupby(por, dropna=False)
            .agg(**{"Peças": ("Peças a transferir", "sum"), "Referências": ("Referência", "nunique"),
                    "SKUs": ("SKU", "nunique"), "Valor a custo (R$)": ("Valor a custo (R$)", "sum"),
                    "Valor a preço de tabela (R$)": ("Valor a preço de tabela (R$)", "sum")})
            .reset_index())


def _ranking_lojas(rank_lojas, rank_lojas_col, p) -> pd.DataFrame:
    rk = rank_lojas[["posicao", "loja", "pecas"]].rename(columns={
        "posicao": "Posição geral", "loja": "Loja", "pecas": f"Peças vendidas {p.janela_venda_dias}d"})
    for (colecao, _), g in rank_lojas_col.sort_values("id_colecao", ascending=False).groupby(
            ["colecao", "id_colecao"], sort=False):
        rk[f"Posição · {colecao}"] = rk["Loja"].map(g.set_index("loja")["posicao"])
    return rk


def resumo_lojas(b, p, proposta, colecao_atual, ranking) -> list:
    rotas = _agrupar(proposta, ["Loja de origem", "Loja de destino"]).sort_values("Peças", ascending=False)
    if len(proposta):
        cruz = proposta.pivot_table(index="Loja de origem", columns="Loja de destino", values="Peças a transferir",
                                    aggfunc="sum", fill_value=0, margins=True, margins_name="Total")
        cruz = cruz.reset_index().rename(columns={"Loja de origem": "Origem \\ destino"})
    else:
        cruz = pd.DataFrame()
    col = _agrupar(proposta, ["Coleção", "Coleção atual"]).sort_values("Peças", ascending=False)
    return [("Indicadores", _kpis(b, p, proposta, colecao_atual)),
            ("Peças por rota (origem → destino)", cruz),
            ("Rotas", rotas.reset_index(drop=True)),
            ("Por coleção", col.reset_index(drop=True)),
            ("Ranking de lojas (geral e por coleção)", ranking)]


def resumo_matriz(b, p, proposta, colecao_atual, ranking, t, estoque_real: bool) -> list:
    mat = t[~t["fisica"] & ~t["bloqueado"]]
    sem_destino = int(mat["transferivel"].sum()) - (int(proposta["Peças a transferir"].sum()) if len(proposta) else 0)
    extra = [("Peças da Matriz que ficam sem destino na rodada", sem_destino),
             ("Estoque dos destinos usado", "estoque real (sem o relatório Loja → Loja)" if estoque_real
              else "estoque real + peças do relatório Loja → Loja")]
    dest = _agrupar(proposta, ["Loja de destino"])
    dest = dest.assign(_pos=dest["Loja de destino"].map(ranking.set_index("Loja")["Posição geral"]))
    dest = dest.sort_values("_pos").rename(columns={"_pos": "Posição da loja"})
    dest.insert(1, "Posição da loja", dest.pop("Posição da loja"))
    col = _agrupar(proposta, ["Coleção", "Coleção atual"]).sort_values("Peças", ascending=False)
    return [("Indicadores", _kpis(b, p, proposta, colecao_atual, extra)),
            ("Por loja de destino", dest.reset_index(drop=True)),
            ("Por coleção", col.reset_index(drop=True)),
            ("Ranking de lojas (geral e por coleção)", ranking)]


# ---------------------------------------------------------------------------
# Critérios de aceite (seção H)
# ---------------------------------------------------------------------------
def conferir(chave, lin, proposta, sep, resumo, t, b, envios, p) -> pd.DataFrame:
    linhas = []
    add = lambda c, r, ok: linhas.append((c, r, _status(ok)))           # noqa: E731
    tp = int(proposta["Peças a transferir"].sum()) if len(proposta) else 0
    ts = int(sep["Quantidade"].sum()) if len(sep) else 0
    tr = int(resumo[0][1].set_index("Indicador").at["Peças propostas", "Valor"])
    add("Soma de peças: Resumo = Proposta = Separação", f"Resumo {tr} · Proposta {tp} · Separação {ts}",
        tr == tp == ts)

    ti = t.set_index(["cnpj", "cod_produto"])
    if len(lin):
        tirado = lin.groupby(["cnpj_origem", "cod_produto"])["pecas"].sum()
        exced = [k for k, q in tirado.items() if q > ti["transferivel"].get(k, 0)]
        neg = [k for k, q in tirado.items() if ti["estoque"].get(k, 0) - q < 0]
        add("Nenhuma linha tira mais do que o saldo da origem", f"{len(exced)} SKU x origem acima do saldo",
            not exced)
        add("Nenhuma origem fica negativa", f"{len(neg)} SKU x origem negativos depois", not neg)

        sd = list(zip(lin["cnpj_destino"], lin["cod_produto"]))
        so = list(zip(lin["cnpj_origem"], lin["cod_produto"]))
        if chave == LOJAS:
            dif = lin["o_no_momento"] - lin["d_no_momento"]
            add(f"Nenhuma linha com O − D < {p.diferenca_minima}", f"{int((dif < p.diferenca_minima).sum())} linha(s)",
                not (dif < p.diferenca_minima).any())
            pos = t.drop_duplicates("cnpj").set_index("cnpj")["posicao"]
            errado = lin["cnpj_origem"].map(pos) <= lin["cnpj_destino"].map(pos)
            add("Nenhuma linha no sentido proibido (L3: só de loja mais baixa para mais alta)",
                f"{int(errado.sum())} linha(s)", not errado.any())
            rec = sum(bool(ti["recem_recebida"].get(k, False)) for k in so)
            add("L4: nenhuma origem recebeu a referência há menos de "
                f"{p.dias_recem_recebida} dias", f"{rec} linha(s)", rec == 0)
            ult = lin.groupby(["cnpj_origem", "cod_produto"])["pecas"].sum()
            zerou = [k for k, q in ult.items() if ti["atual"].get(k, 0) - q <= 0]
            add("L5: nenhuma loja de origem fica com 0 do SKU", f"{len(zerou)} SKU x origem", not zerou)
        else:
            nao_vende = sum(not bool(ti["vende"].get(k, False)) for k in sd)
            com_d = int((lin["d_no_momento"] != 0).sum())
            add("M1: todo destino vendeu o SKU nos 30 dias e tinha D = 0",
                f"{nao_vende} sem venda · {com_d} com D > 0", nao_vende + com_d == 0)

        bl = ti["bloqueado"]
        v_nova = int(lin["referencia"].map(t.drop_duplicates("referencia").set_index("referencia")["nova"])
                     .fillna(False).sum())
        v_bloq = sum(bool(bl.get(k, False)) for k in so) + sum(bool(bl.get(k, False)) for k in sd)
        v_vv = sum(R.bloqueado_vai_e_volta(envios, r, o, d, p.anti_vai_e_volta_escopo)
                   for r, o, d in zip(lin["referencia"], lin["cnpj_origem"], lin["cnpj_destino"]))
        add("C3: referência nova, saldo negativo / transferência sem par, vai-e-volta",
            f"nova {v_nova} · dado ruim {v_bloq} · vai-e-volta {v_vv}", v_nova + v_bloq + v_vv == 0)

        acima = int((proposta["Destino depois (SKU)"] > proposta["Teto de venda do destino (SKU)"]).sum())
        add("C2: nenhum destino acima do Teto de venda (neste relatório)", f"{acima} linha(s)", acima == 0)

        est_mv = b.estoque.groupby(["cnpj", "cod_produto"])["estoque"].sum().clip(lower=0)
        dif = sum(est_mv.get(k, 0) != a - tr_ for k, a, tr_ in zip(so, lin["o_antes"], lin["o_transito"]))
        if chave == LOJAS:
            dif += sum(est_mv.get(k, 0) != a - tr_ for k, a, tr_ in zip(sd, lin["d_antes"], lin["d_transito"]))
        add("Estoque antes (sem trânsito) bate com o saldo atual do Microvix (fato_estoque)",
            f"{dif} célula(s) diferente(s)", dif == 0)

    faixa = (p.conferencia or {}).get(f"faixa_pecas_{chave}")
    if faixa:
        add(f"Faixa de sanidade: entre {faixa[0]} e {faixa[1]} peças", f"{tp} peças",
            True if faixa[0] <= tp <= faixa[1] else "EXPLICAR")
    add(f"Teste de mesa: 10 linhas conferidas pelo Miguel (conferir_referencia.py), incluindo a 012126",
        "a fazer", "PENDENTE")
    return pd.DataFrame(linhas, columns=["Critério", "Resultado", "Status"])


def conferir_juntos(t, r1: Resultado, r2: Resultado, tabelas: dict, estoque_real: bool) -> pd.DataFrame:
    linhas = []
    add = lambda c, r, ok: linhas.append((c, r, _status(ok)))           # noqa: E731
    ti = t.set_index(["cnpj", "cod_produto"])
    rec = pd.concat([r1.linhas.assign(rel=1), r2.linhas.assign(rel=2)])
    if len(rec):
        g = rec.groupby(["cnpj_destino", "cod_produto"]).agg(pecas=("pecas", "sum"), rels=("rel", "nunique"))
        acima = [k for k, x in g.iterrows() if ti["atual"].get(k, 0) + x["pecas"] > ti["teto"].get(k, 1)]
        nos_dois = g[g["rels"] > 1]
        dois_acima = [k for k in nos_dois.index if k in set(acima)]
        falha = "EXPLICAR" if estoque_real else False
        add("Nenhum destino fica acima do Teto de venda, somando os dois relatórios",
            f"{len(acima)} SKU x destino" + (" (Matriz calculada sobre o estoque real: some se o Loja → Loja não "
                                              "for executado)" if acima and estoque_real else ""),
            True if not acima else falha)
        add("Nenhum SKU x destino nos dois relatórios com soma acima do Teto",
            f"{len(nos_dois)} SKU x destino nos dois · {len(dois_acima)} acima do Teto",
            True if not dois_acima else falha)
    cob = [f"{aba}: {c}" for aba, df in tabelas.items() for c in df.columns if "cobertura" in str(c).lower()]
    add("Nenhuma coluna ou indicador de Cobertura nos arquivos", f"{len(cob)} coluna(s)" +
        (f": {', '.join(cob)}" if cob else ""), not cob)
    return pd.DataFrame(linhas, columns=["Critério", "Resultado", "Status"])


# ---------------------------------------------------------------------------
# Seção 5: reconciliação por loja, na data da rodada
# ---------------------------------------------------------------------------
def reconciliar(b: Base, t: pd.DataFrame, p: Parametros) -> pd.DataFrame:
    jan = R.vendas_na_janela(b.vendas, b.data_ref, p.janela_venda_dias)
    mv = b.estoque.assign(q=b.estoque["estoque"].clip(lower=0)).groupby("cnpj")["q"].sum()
    usado = t.groupby("cnpj").agg(atual=("atual", "sum"), transito=("transito", "sum"), v30=("v30_sku", "sum"))
    pipe = jan.groupby("cnpj")["quantidade"].sum()
    r = b.lojas.set_index("cnpj")[["loja", "codigo_loja"]].join(usado).join(mv.rename("mv")).join(
        pipe.rename("pipe")).fillna(0).sort_values("codigo_loja")
    out = pd.DataFrame({
        "Loja": r["loja"], "Estoque no Microvix (saldo > 0)": r["mv"], "Em trânsito para a loja": r["transito"],
        "Estoque usado na decisão (O/D)": r["atual"],
        "Diferença sem a causa trânsito": r["atual"] - r["transito"] - r["mv"],
        f"Vendas {p.janela_venda_dias}d no pipeline": r["pipe"],
        f"Vendas {p.janela_venda_dias}d usadas na decisão": r["v30"],
    })
    base = (p.conferencia or {}).get("data_base_pedido")
    if base:
        base = pd.Timestamp(base).date()
        jb = R.vendas_na_janela(b.vendas[b.vendas["data"] <= pd.Timestamp(base)], base, p.janela_venda_dias)
        vb = jb.groupby("cnpj")["quantidade"].sum().reindex(r.index).fillna(0)
        out[f"Vendas {p.janela_venda_dias}d até {base:%d/%m} (base do pedido)"] = vb.to_numpy()
        out[f"Diferença por {(b.data_ref - base).days} dia(s) a mais de venda"] = (r["pipe"] - vb).to_numpy()
    tot = out.select_dtypes("number").sum()
    out = pd.concat([out, pd.DataFrame([{"Loja": "Total", **tot.to_dict()}])], ignore_index=True)
    return out.reset_index(drop=True)


def conferir_reconciliacao(rec: pd.DataFrame, p: Parametros) -> list[tuple]:
    tol = (p.conferencia or {}).get("tolerancia", 0.02)
    r = rec[rec["Loja"] != "Total"]
    mv = r["Estoque no Microvix (saldo > 0)"]
    fora_e = r[(r["Diferença sem a causa trânsito"].abs() > tol * mv.clip(lower=1))]["Loja"].tolist()
    vp = r[f"Vendas {p.janela_venda_dias}d no pipeline"]
    vu = r[f"Vendas {p.janela_venda_dias}d usadas na decisão"]
    fora_v = r[(vp - vu).abs() > tol * vp.abs().clip(lower=1)]["Loja"].tolist()
    t = rec[rec["Loja"] == "Total"].iloc[0]
    return [
        (f"Seção 5 · estoque por loja = Microvix + trânsito (tolerância {tol:.0%})",
         f"trânsito {t['Em trânsito para a loja']:.0f} peças; fora: {', '.join(fora_e) or 'nenhuma'}",
         _status(not fora_e)),
        (f"Seção 5 · vendas {p.janela_venda_dias}d por loja = venda líquida do pipeline (tolerância {tol:.0%})",
         f"pipeline {t[f'Vendas {p.janela_venda_dias}d no pipeline']:.0f} · usadas "
         f"{t[f'Vendas {p.janela_venda_dias}d usadas na decisão']:.0f}; fora: {', '.join(fora_v) or 'nenhuma'}",
         _status(not fora_v)),
    ]


# ---------------------------------------------------------------------------
# Dados ruins e Notas
# ---------------------------------------------------------------------------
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


def montar_notas(b, p, rel1: Relatorio, rel2: Relatorio, novas, sem_par, t, estoque_real) -> pd.DataFrame:
    sem_custo = sum(int(r.proposta["Valor a custo (R$)"].isna().sum()) for r in (rel1, rel2))
    sem_preco = sum(int(r.proposta["Valor a preço de tabela (R$)"].isna().sum()) for r in (rel1, rel2))
    j = p.janela_venda_dias
    itens = [
        ("Pedido", "T1 v3.1 · Proposta de transferência em dois relatórios: Loja → Loja e Matriz → Lojas. É uma "
                   "sugestão para aprovação (Miguel e Diretora de Estilo); o lançamento no Microvix fica com a "
                   "operação."),
        ("Origem dos dados", f"Camada curated do pipeline: saldo atual do Microvix (fato_estoque), vendas líquidas "
                             f"(fato_vendas), entradas (fato_entradas) e livro-razão de movimentos "
                             f"(fato_movimento_estoque). Dados até {b.data_ref:%d/%m/%Y}."),
        ("Nível de cálculo", "SKU (referência x cor x tamanho). O = peças do SKU na origem, D = no destino, as duas "
                             "com as peças em trânsito já enviadas. Não se usa Cobertura em nenhuma regra."),
        ("Ranking de lojas", f"Lojas físicas por peças vendidas nos últimos {j} dias, todas as coleções. Matriz "
                             "fora. Recalculado a cada rodada."),
        ("Ranking de produtos", "Referências por peças vendidas na rede (inclui o e-commerce). Só ordena as linhas "
                                "(C4: produto mais vendido primeiro, depois a loja de destino pelo ranking)."),
        ("Teto de venda", f"O destino não fica com mais peças do SKU do que vendeu dele nos últimos {j} dias "
                          "(mínimo 1). Só recebe a loja física que vendeu pelo menos 1 peça do SKU (C1)."),
        ("Loja → Loja (relatório 1)",
         f"Cede a loja física mais baixa no ranking que o destino, quando O − D >= {p.diferenca_minima} (L1, L3). "
         "Move metade da diferença, para baixo, limitado pelo Teto e pelo saldo físico da origem (L2). Destinos do "
         "topo do ranking para baixo; com várias origens possíveis, primeiro a de maior O − D (empate: a mais baixa "
         "no ranking), recalculando O e D a cada movimento. A loja que cedeu o SKU na rodada não recebe o mesmo SKU "
         f"na rodada. Loja que recebeu a referência há menos de {p.dias_recem_recebida} dias não cede (L4). A "
         "origem nunca fica com 0 do SKU (L5, resulta de L2)."),
        ("Matriz → Lojas (relatório 2)",
         "Recebe a loja física que vendeu o SKU e tem D = 0 (M1), até o Teto de venda (M2). A Matriz cede todo o "
         "saldo transferível; reservas abertas já vêm descontadas do saldo do Microvix (M3). Faltando peça, atende "
         "pelo ranking de lojas (M4). " + (
             "Nesta rodada o relatório 2 foi calculado sobre o estoque REAL (opção do M5): se o relatório 1 for "
             "executado também, confira o Teto nos SKUs que aparecem nos dois."
             if estoque_real else
             "O relatório 2 considera os destinos já com as peças do relatório 1 (M5): um SKU x destino não recebe "
             "das duas origens acima do Teto. Se o relatório 1 não for aprovado, rode com --matriz-estoque-real.")),
        ("Antes e depois", "Antes = saldo do Microvix + peças em trânsito para a loja. Depois = antes, com todas as "
                           "linhas do relatório (um SKU pode sair da mesma origem para mais de um destino). No "
                           "relatório 2, o antes do destino já inclui o relatório 1 (é sempre 0, pela regra M1)."),
        ("Em trânsito", f"Transferência enviada há até {p.dias_transito} dias sem entrada no destino conta no "
                        f"destino ({int(t['transito'].sum())} peças hoje). Mais antiga vai para Dados ruins "
                        f"({len(sem_par)} itens) e o SKU sai da proposta nas duas pontas."),
        ("Anti vai-e-volta", f"Escopo '{p.anti_vai_e_volta_escopo}': " + (
            f"a loja que enviou a referência nos últimos {p.dias_anti_vai_e_volta} dias não a recebe de ninguém (C3)."
            if p.anti_vai_e_volta_escopo == "loja" else
            f"a referência não volta para quem a enviou nos últimos {p.dias_anti_vai_e_volta} dias.")),
        ("Referências novas", f"{len(novas)} referência(s) com primeira entrada na rede há menos de "
                              f"{p.dias_peca_nova} dias ficaram de fora: {', '.join(sorted(novas)) or '—'}."),
        ("Barrados · Loja → Loja", " · ".join(f"{k}: {v}" for k, v in rel1.barrados.items())),
        ("Barrados · Matriz → Lojas", " · ".join(f"{k}: {v}" for k, v in rel2.barrados.items())),
        ("Valores", "Custo = custo médio do SKU na origem; preço de tabela = preço de venda atual do SKU na "
                    "origem (fato_estoque)." + (f" {sem_custo} linha(s) sem custo e {sem_preco} sem preço: valor em "
                                                "branco." if sem_custo or sem_preco else "")),
        ("Fora do escopo", "E-commerce como destino, peças paradas sem loja receptora, falta sem solução, "
                           "promoção/liquidação, frete, lançamento no Microvix. Fora da v1: retorno da execução e "
                           "teste retroativo."),
    ]
    return pd.DataFrame(itens, columns=["Item", "Descrição"])


# ---------------------------------------------------------------------------
# Tudo junto
# ---------------------------------------------------------------------------
def montar(b: Base, p: Parametros, t: pd.DataFrame, sku: pd.DataFrame, r1: Resultado, r2: Resultado,
           rank_lojas, rank_lojas_col, rank_prod, sem_par, novas, envios, colecao_atual: str,
           estoque_real: bool) -> Entrega:
    lojas = b.lojas.set_index("cnpj")["loja"]
    prod = b.produtos.set_index("cod_produto")
    nomes = nome_produto(b.produtos)
    ranking = _ranking_lojas(rank_lojas, rank_lojas_col, p)

    l1 = _enriquecer(r1.linhas, t, b, rank_prod, nomes, r1.depois, None)
    prop1 = proposta_lojas(l1, p, colecao_atual)
    sep1 = separacao(prop1, ["Loja de origem", "Loja de destino"])
    res1 = resumo_lojas(b, p, prop1, colecao_atual, ranking)

    antes2 = None if estoque_real else r1.depois
    l2 = _enriquecer(r2.linhas, t, b, rank_prod, nomes, r2.depois, antes2)
    prop2 = proposta_matriz(l2, p, colecao_atual)
    sep2 = separacao(prop2, ["Loja de destino"])
    res2 = resumo_matriz(b, p, prop2, colecao_atual, ranking, t, estoque_real)

    conf1 = conferir(LOJAS, l1, prop1, sep1, res1, t, b, envios, p)
    conf2 = conferir(MATRIZ, l2, prop2, sep2, res2, t, b, envios, p)
    rel1 = Relatorio(LOJAS, TITULO[LOJAS], res1, prop1.drop(columns="_ordem_tamanho"), sep1, conf1, r1.barrados)
    rel2 = Relatorio(MATRIZ, TITULO[MATRIZ], res2, prop2.drop(columns="_ordem_tamanho"), sep2, conf2, r2.barrados)

    ruins = dados_ruins(b, sku, sem_par, lojas, prod)
    rec = reconciliar(b, t, p)
    tabelas = {f"{r.titulo} · {n}": df for r in (rel1, rel2) for n, df in
               [("Proposta", r.proposta), ("Separação", r.separacao)] + list(r.resumo)}
    tabelas.update({"Dados ruins": ruins, "Reconciliação": rec})
    conf = conferir_juntos(t, r1, r2, tabelas, estoque_real)
    conf = pd.concat([conf, pd.DataFrame(conferir_reconciliacao(rec, p), columns=conf.columns)], ignore_index=True)
    notas = montar_notas(b, p, rel1, rel2, novas, sem_par, t, estoque_real)
    return Entrega(b.data_ref, colecao_atual, rel1, rel2, ruins, notas, conf, rec,
                   pd.DataFrame(p.tabela(), columns=["Parâmetro", "Valor"]), estoque_real)
