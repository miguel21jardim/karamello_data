"""Performance de vendedoras (V1): vendedora x loja x mês, com ranking do mês para os donos.

Métricas (termos do knowledge/dicionario-metricas.md):
- Faturamento líquido = vendas − devoluções − trocas (fato_vendas já traz devolução e troca negativas;
  valor = total da linha, com desconto).
- Peças = peças vendidas − devolvidas − trocadas.
- Cupons = documentos com ao menos um item de venda. Ticket = faturamento líquido ÷ cupons.
  Peças por cupom = peças ÷ cupons.
- Desconto médio realizado = 1 − (valor vendido ÷ valor a preço de tabela da época), só nos itens de venda
  com preço de tabela.
- Devoluções e trocas (R$) e % sobre a venda bruta. Ficam com quem LANÇOU a devolução/troca no Microvix, que
  pode não ser quem fez a venda (decisão da V1, a confirmar com a gestão).
- Participação = faturamento líquido da vendedora ÷ o da loja no mês (no ranking: ÷ o total das vendedoras do ranking,
  sem e-commerce, sem vendedora e sem usuário Sistema).
- Variação = faturamento líquido contra o mês anterior, na mesma loja (no ranking: somando as lojas).

Regras:
- E-commerce = vendas da Matriz (loja 1): todas as vendas registradas no CNPJ da Matriz são do site. Aparecem
  no detalhe e no resumo por loja, mas ficam fora do ranking das vendedoras.
- Venda sem vendedora (código vazio ou 0) vira "Sem vendedora": entra no detalhe, fora do ranking.
- Usuário genérico "Sistema" do Microvix (USUARIOS_SISTEMA): entra no detalhe, fora do ranking.
- Nome da vendedora: data/curated/dim_vendedor.parquet (python extract.py vendedores + transform.py). Sem ela,
  o relatório sai só com o código.
- Mês parcial: o mês do último dia com venda na fato_vendas, se esse dia não é o último do mês.
- Sem meta, sem comissão e sem margem nesta versão.

Uso:
    python performance_vendedoras.py                 # ranking do último mês com venda
    python performance_vendedoras.py --mes 2026-11   # ranking de outro mês (o detalhe traz sempre todos)
Saída: data/gold/performance_vendedoras/performance_vendedoras.xlsx (nome fixo, sobrescrito a cada execução)
"""
import argparse
import calendar
import datetime as dt
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from caminhos import CURATED, pasta_relatorio, relativo
from log_etapa import aviso

CODIGO_ECOMMERCE = 1            # ref/lojas.csv: 1 - Matriz (e-commerce)
SEM_VENDEDORA = "Sem vendedora"
# usuários genéricos do Microvix (não são pessoas): ficam no detalhe, fora do Ranking. Nome em minúsculas.
USUARIOS_SISTEMA = {"sistema"}
ARQUIVO = "performance_vendedoras.xlsx"


# ---------- cálculo ----------
_COLS_ITEM = ["tipo_movimento", "preco_tabela", "quantidade", "valor_liquido", "documento_id"]


def _metricas(g: pd.DataFrame) -> pd.Series:
    venda = g["tipo_movimento"] == "Venda"
    com_tabela = venda & (g["preco_tabela"] > 0)
    tabela = (g.loc[com_tabela, "preco_tabela"] * g.loc[com_tabela, "quantidade"]).sum()
    return pd.Series({
        "venda_bruta": g.loc[venda, "valor_liquido"].sum(),
        "devolucoes": -g.loc[g["tipo_movimento"] == "Devolução", "valor_liquido"].sum(),
        "trocas": -g.loc[g["tipo_movimento"] == "Troca", "valor_liquido"].sum(),
        "faturamento": g["valor_liquido"].sum(),
        "pecas": g["quantidade"].sum(),
        "cupons": g.loc[venda, "documento_id"].nunique(),
        "_vendido_com_tabela": g.loc[com_tabela, "valor_liquido"].sum(),
        "_tabela": tabela,
    })


def _derivadas(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    cup = df["cupons"].where(df["cupons"] > 0)
    df["ticket"] = df["faturamento"] / cup
    df["pecas_por_cupom"] = df["pecas"] / cup
    df["desconto"] = 1 - df["_vendido_com_tabela"] / df["_tabela"].where(df["_tabela"] > 0)
    df["dev_trocas"] = df["devolucoes"] + df["trocas"]
    df["pct_dev_trocas"] = df["dev_trocas"] / df["venda_bruta"].where(df["venda_bruta"] > 0)
    rs = ["venda_bruta", "devolucoes", "trocas", "faturamento", "dev_trocas"]
    df[rs] = df[rs].astype(float).round(2)
    return df.drop(columns=["_vendido_com_tabela", "_tabela"])


def mes_anterior(mes: str) -> str:
    return (pd.Period(mes, "M") - 1).strftime("%Y-%m")


def eh_sistema(v: pd.DataFrame) -> pd.Series:
    return v["vendedora"].astype("string").str.strip().str.lower().isin(USUARIOS_SISTEMA).fillna(False)


def preparar(vendas: pd.DataFrame, lojas: pd.DataFrame, vendedores: pd.DataFrame | None) -> pd.DataFrame:
    """Itens de venda com mês, loja, canal e nome da vendedora."""
    v = vendas.merge(lojas[["cnpj", "codigo_loja", "loja"]], on="cnpj", how="left")
    v["loja"] = v["loja"].fillna("Loja " + v["cnpj"].astype(str))
    v["canal"] = (v["codigo_loja"] == CODIGO_ECOMMERCE).map({True: "E-commerce", False: "Loja física"})
    v["mes"] = pd.to_datetime(v["data"]).dt.strftime("%Y-%m")
    cod = pd.to_numeric(v["cod_vendedor"], errors="coerce")
    v["cod_vendedor"] = cod.where(cod > 0).astype("Int64")
    if vendedores is not None and len(vendedores):
        cad = vendedores[["cod_vendedor", "nome_vendedor", "ativo", "data_saida"]].copy()
        cad["cod_vendedor"] = cad["cod_vendedor"].astype("Int64")
        v = v.merge(cad, on="cod_vendedor", how="left")
    else:
        v["nome_vendedor"], v["ativo"], v["data_saida"] = pd.NA, pd.NA, pd.NaT
    cadastrada = v["nome_vendedor"].notna()
    inativa = ~v["ativo"].astype("boolean").fillna(False).astype(bool) | v["data_saida"].notna()
    v["situacao"] = "Sem cadastro"
    v.loc[cadastrada, "situacao"] = "Ativa"
    v.loc[cadastrada & inativa, "situacao"] = "Inativa/desligada"
    v["vendedora"] = v["nome_vendedor"].fillna("Código " + v["cod_vendedor"].astype("string"))
    sem = v["cod_vendedor"].isna()
    v.loc[sem, "vendedora"] = SEM_VENDEDORA
    v.loc[sem, "situacao"] = ""
    return v


def detalhe_vendedora_loja_mes(v: pd.DataFrame) -> pd.DataFrame:
    chave = ["mes", "canal", "codigo_loja", "loja", "cod_vendedor", "vendedora", "situacao"]
    df = (v.groupby(chave, dropna=False)[_COLS_ITEM].apply(_metricas).reset_index())
    df = _derivadas(df)
    loja_mes = df.groupby(["mes", "loja"])["faturamento"].transform("sum")
    df["participacao"] = df["faturamento"] / loja_mes.where(loja_mes != 0)
    ant = df[["mes", "loja", "cod_vendedor", "faturamento"]].copy()
    ant["mes"] = ant["mes"].map(lambda m: (pd.Period(m, "M") + 1).strftime("%Y-%m"))
    df = df.merge(ant.rename(columns={"faturamento": "faturamento_ant"}),
                  on=["mes", "loja", "cod_vendedor"], how="left")
    df["variacao"] = df["faturamento"] / df["faturamento_ant"].where(df["faturamento_ant"] > 0) - 1
    df["posicao_loja"] = (df.assign(_ok=df["cod_vendedor"].notna())
                          .groupby(["mes", "loja", "_ok"])["faturamento"].rank(ascending=False, method="min"))
    df.loc[df["cod_vendedor"].isna(), "posicao_loja"] = pd.NA
    return df.sort_values(["mes", "codigo_loja", "posicao_loja"], ascending=[False, True, True],
                          na_position="last").reset_index(drop=True)


def ranking(v: pd.DataFrame, mes: str) -> pd.DataFrame:
    """Vendedoras das lojas físicas no mês, somando as lojas em que venderam. Fora e-commerce e sem vendedora."""
    fisica = v[(v["canal"] == "Loja física") & v["cod_vendedor"].notna() & ~eh_sistema(v)]
    chave = ["cod_vendedor", "vendedora", "situacao"]

    def consolidar(m):
        x = fisica[fisica["mes"] == m]
        if x.empty:
            return pd.DataFrame(columns=chave + ["faturamento"])
        r = x.groupby(chave, dropna=False)[_COLS_ITEM].apply(_metricas).reset_index()
        lojas_v = x.groupby("cod_vendedor")["loja"].agg(lambda s: ", ".join(sorted(s.unique())))
        r["lojas"] = r["cod_vendedor"].map(lojas_v)
        return r

    r = consolidar(mes)
    if r.empty:
        return r
    r = _derivadas(r)
    total = r["faturamento"].sum()
    r["participacao"] = r["faturamento"] / total if total else pd.NA
    ant = consolidar(mes_anterior(mes))[["cod_vendedor", "faturamento"]]
    r = r.merge(ant.rename(columns={"faturamento": "faturamento_ant"}), on="cod_vendedor", how="left")
    r["variacao"] = r["faturamento"] / r["faturamento_ant"].where(r["faturamento_ant"] > 0) - 1
    r = r.sort_values(["faturamento", "cupons"], ascending=False).reset_index(drop=True)
    r.insert(0, "posicao", range(1, len(r) + 1))
    r.insert(1, "mes", mes)
    return r


def resumo_lojas(v: pd.DataFrame) -> pd.DataFrame:
    df = v.groupby(["mes", "canal", "codigo_loja", "loja"])[_COLS_ITEM].apply(_metricas).reset_index()
    df = _derivadas(df)
    sem = v[v["cod_vendedor"].isna()].groupby(["mes", "loja"])["valor_liquido"].sum()
    df["sem_vendedora"] = [sem.get((m, l), 0.0) for m, l in zip(df["mes"], df["loja"])]
    df["pct_sem_vendedora"] = df["sem_vendedora"] / df["faturamento"].where(df["faturamento"] != 0)
    df["vendedoras"] = [v[(v["mes"] == m) & (v["loja"] == l)]["cod_vendedor"].nunique()
                        for m, l in zip(df["mes"], df["loja"])]
    return df.sort_values(["mes", "codigo_loja"], ascending=[False, True]).reset_index(drop=True)


def mes_parcial(ultima_venda: dt.date) -> str | None:
    """Mês do último dia com venda, se esse dia não fecha o mês."""
    ultimo_dia = calendar.monthrange(ultima_venda.year, ultima_venda.month)[1]
    return None if ultima_venda.day == ultimo_dia else f"{ultima_venda:%Y-%m}"


# ---------- Excel ----------
F_CAB = Font(bold=True, color="FFFFFF")
P_CAB = PatternFill("solid", fgColor="7B4B3A")
P_PARCIAL = PatternFill("solid", fgColor="FFF2CC")
FMT = {"R$": '"R$" #,##0.00', "int": "#,##0", "dec": "#,##0.00", "pct": "0.0%", "txt": "@"}

# coluna interna -> (título, formato, largura)
COLS_RANKING = {
    "posicao": ("Posição", "int", 8), "mes": ("Mês", "txt", 9), "vendedora": ("Vendedora", "txt", 28),
    "cod_vendedor": ("Código", "int", 8), "situacao": ("Situação", "txt", 16), "lojas": ("Lojas", "txt", 22),
    "faturamento": ("Faturamento líquido (R$)", "R$", 16), "faturamento_ant": ("Mês anterior (R$)", "R$", 16),
    "variacao": ("Var. vs mês anterior", "pct", 11), "participacao": ("Participação no ranking", "pct", 13),
    "cupons": ("Cupons", "int", 9), "ticket": ("Ticket (R$)", "R$", 12), "pecas": ("Peças", "int", 9),
    "pecas_por_cupom": ("Peças por cupom", "dec", 10), "desconto": ("Desconto médio realizado", "pct", 11),
    "venda_bruta": ("Venda bruta (R$)", "R$", 16), "dev_trocas": ("Devoluções + trocas (R$)", "R$", 14),
    "pct_dev_trocas": ("% devoluções + trocas", "pct", 11),
}
COLS_DETALHE = {
    "mes": ("Mês", "txt", 9), "canal": ("Canal", "txt", 12), "loja": ("Loja", "txt", 18),
    "posicao_loja": ("Posição na loja", "int", 9), "vendedora": ("Vendedora", "txt", 28),
    "cod_vendedor": ("Código", "int", 8), "situacao": ("Situação", "txt", 16),
    "faturamento": ("Faturamento líquido (R$)", "R$", 16), "faturamento_ant": ("Mês anterior (R$)", "R$", 16),
    "variacao": ("Var. vs mês anterior", "pct", 11), "participacao": ("Participação na loja", "pct", 11),
    "cupons": ("Cupons", "int", 9), "ticket": ("Ticket (R$)", "R$", 12), "pecas": ("Peças", "int", 9),
    "pecas_por_cupom": ("Peças por cupom", "dec", 10), "desconto": ("Desconto médio realizado", "pct", 11),
    "venda_bruta": ("Venda bruta (R$)", "R$", 16), "devolucoes": ("Devoluções (R$)", "R$", 13),
    "trocas": ("Trocas (R$)", "R$", 13), "pct_dev_trocas": ("% devoluções + trocas", "pct", 11),
}
COLS_LOJAS = {
    "mes": ("Mês", "txt", 9), "canal": ("Canal", "txt", 12), "loja": ("Loja", "txt", 18),
    "vendedoras": ("Vendedoras com venda", "int", 11), "faturamento": ("Faturamento líquido (R$)", "R$", 16),
    "cupons": ("Cupons", "int", 9), "ticket": ("Ticket (R$)", "R$", 12), "pecas": ("Peças", "int", 9),
    "pecas_por_cupom": ("Peças por cupom", "dec", 10), "desconto": ("Desconto médio realizado", "pct", 11),
    "venda_bruta": ("Venda bruta (R$)", "R$", 16), "dev_trocas": ("Devoluções + trocas (R$)", "R$", 14),
    "pct_dev_trocas": ("% devoluções + trocas", "pct", 11),
    "sem_vendedora": ("Venda sem vendedora (R$)", "R$", 14), "pct_sem_vendedora": ("% sem vendedora", "pct", 11),
}


def _aba(wb: Workbook, nome: str, df: pd.DataFrame, cols: dict, parcial: str | None):
    """Cabeçalho na linha 1 (padrão das planilhas novas), filtro, painel congelado e mês parcial em amarelo."""
    ws = wb.create_sheet(nome)
    for j, (c, (tit, _, larg)) in enumerate(cols.items(), start=1):
        cel = ws.cell(1, j, tit)
        cel.font, cel.fill = F_CAB, P_CAB
        cel.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.column_dimensions[get_column_letter(j)].width = larg
    ws.row_dimensions[1].height = 45
    for i, row in enumerate(df[list(cols)].itertuples(index=False), start=2):
        destacar = parcial is not None and "mes" in cols and row[list(cols).index("mes")] == parcial
        for j, (valor, (_, fmt, _)) in enumerate(zip(row, cols.values()), start=1):
            if valor is None or valor is pd.NA or (isinstance(valor, float) and pd.isna(valor)):
                valor = None
            elif hasattr(valor, "item"):
                valor = valor.item()
            cel = ws.cell(i, j, valor)
            cel.number_format = FMT[fmt]
            if destacar:
                cel.fill = P_PARCIAL
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{max(len(df), 1) + 1}"
    return ws


def notas(mes_rank: str, parcial: str | None, ultima_venda: dt.date, v: pd.DataFrame, tem_cadastro: bool):
    sem = v[v["cod_vendedor"].isna()]
    fisica = v[v["canal"] == "Loja física"]
    sem_fis = sem[sem["canal"] == "Loja física"]["valor_liquido"].sum()
    linhas = [
        ("Relatório", "Performance de vendedoras · V1"),
        ("Gerado em", f"{dt.datetime.now():%d/%m/%Y %H:%M}"),
        ("Dados até", f"{ultima_venda:%d/%m/%Y}" + (f" · {parcial} é mês parcial (linhas em amarelo)" if parcial else "")),
        ("Período", f"{v['mes'].min()} a {v['mes'].max()} (todo o histórico do Microvix)"),
        ("Mês do ranking", mes_rank + (" (parcial)" if mes_rank == parcial else "")),
        ("Fonte", "data/curated/fato_vendas (Microvix, LinxMovimento), dim_loja"
                  + (", dim_vendedor (LinxVendedores)" if tem_cadastro else "")),
        ("", ""),
        ("Faturamento líquido", "Vendas − devoluções − trocas, em R$ (valor total da linha, com desconto). "
                                "Sem cancelados e sem transferências"),
        ("Peças", "Peças vendidas − devolvidas − trocadas"),
        ("Cupons", "Documentos com ao menos um item de venda"),
        ("Ticket", "Faturamento líquido ÷ cupons"),
        ("Peças por cupom", "Peças ÷ cupons"),
        ("Desconto médio realizado", "1 − (valor vendido ÷ valor a preço de tabela da época), nos itens de venda "
                                     "com preço de tabela"),
        ("Devoluções + trocas", "Valor das peças devolvidas e das peças que voltaram em troca. % = ÷ venda bruta"),
        ("Participação", "Faturamento líquido da vendedora ÷ o da loja no mês (Ranking: ÷ o total das "
                         "vendedoras do Ranking, sem e-commerce, sem vendedora e sem usuário Sistema)"),
        ("Var. vs mês anterior", "Faturamento líquido do mês ÷ o do mês anterior − 1 (na mesma loja; no "
                                 "Ranking, somando as lojas). Vazio quando não vendeu no mês anterior. "
                                 "Atenção: mês parcial comparado com mês fechado"),
        ("", ""),
        ("Trocas e devoluções", "Ficam com quem LANÇOU a devolução ou a troca no Microvix, que pode não ser quem "
                                "fez a venda (decisão da V1, a confirmar com a gestão)"),
        ("E-commerce", "Vendas da Matriz (loja 1) = e-commerce. Aparecem no detalhe e no resumo por loja, "
                       "fora do Ranking"),
        ("Sem vendedora", f"Itens sem código de vendedora: R$ {sem['valor_liquido'].sum():,.2f} no período, "
                          f"dos quais R$ {sem_fis:,.2f} em lojas físicas "
                          f"({sem_fis / fisica['valor_liquido'].sum():.1%} da venda delas). Fora do Ranking"
                          if fisica["valor_liquido"].sum() else "Fora do Ranking"),
        ("Usuário Sistema", "Vendas lançadas pelo usuário genérico \"Sistema\" do Microvix: aparecem no "
                            "detalhe e no resumo por loja, fora do Ranking"),
        ("Vendedora em mais de uma loja", "No detalhe, uma linha por loja; no Ranking, as lojas somadas"),
        ("Situação", "Do cadastro do Microvix: Ativa, Inativa/desligada ou Sem cadastro"
                     + ("" if tem_cadastro else ". Cadastro não extraído: rode python extract.py vendedores "
                                                "e python transform.py para ver os nomes")),
        ("Fora desta versão", "Meta, comissão e margem bruta"),
        ("Privacidade", "Só nome e código da vendedora; sem CPF, telefone ou endereço. Dado de funcionária: "
                        "os donos decidem quem recebe"),
    ]
    return linhas


def gravar(caminho: Path, rank, det, lojas_df, linhas_notas, parcial):
    wb = Workbook()
    wb.remove(wb.active)
    _aba(wb, "Ranking", rank, COLS_RANKING, parcial)
    _aba(wb, "Vendedora x loja x mês", det, COLS_DETALHE, parcial)
    _aba(wb, "Lojas x mês", lojas_df, COLS_LOJAS, parcial)
    ws = wb.create_sheet("NOTAS")
    for i, (a, b) in enumerate(linhas_notas, start=1):
        ws.cell(i, 1, a).font = Font(bold=True)
        ws.cell(i, 2, b).alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 30, 110
    wb.save(caminho)


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--mes", help="mês do ranking, AAAA-MM (padrão: último mês com venda)")
    args = ap.parse_args()

    vendas = pd.read_parquet(CURATED / "fato_vendas.parquet")
    lojas = pd.read_parquet(CURATED / "dim_loja.parquet")
    arq_vend = CURATED / "dim_vendedor.parquet"
    vendedores = pd.read_parquet(arq_vend) if arq_vend.exists() else None
    if vendedores is None:
        aviso("sem dim_vendedor: o relatório sai só com o código (rode extract.py vendedores e transform.py)")

    v = preparar(vendas, lojas, vendedores)
    ultima = pd.to_datetime(v["data"]).max().date()
    parcial = mes_parcial(ultima)
    mes_rank = args.mes or v["mes"].max()
    if mes_rank not in set(v["mes"]):
        raise SystemExit(f"ERRO: sem vendas em {mes_rank}")

    rank = ranking(v, mes_rank)
    det = detalhe_vendedora_loja_mes(v)
    res = resumo_lojas(v)
    sem_cad = det[(det["situacao"] == "Sem cadastro")]["cod_vendedor"].nunique()
    if vendedores is not None and sem_cad:
        aviso(f"{sem_cad} código(s) de vendedora com venda e sem cadastro no LinxVendedores")

    caminho = pasta_relatorio("performance_vendedoras") / ARQUIVO
    gravar(caminho, rank, det, res, notas(mes_rank, parcial, ultima, v, vendedores is not None), parcial)
    print(f"gravado: {relativo(caminho)} (ranking {mes_rank}: {len(rank)} vendedoras · detalhe {len(det)} linhas)")


if __name__ == "__main__":
    main()
