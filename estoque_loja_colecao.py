"""Estoque atual de cada loja consolidado por coleção (peças e valor), em Excel.

Uso (da raiz do repositório, depois do transform.py):
    python estoque_loja_colecao.py             # grava data/gold/estoque_loja_colecao/06_estoque_loja_colecao.xlsx
    python estoque_loja_colecao.py --detalhe   # + conferências no console
    python run_pipeline.py --so estoque_colecao

Saída (nome fixo, sobrescreve a cada execução, para o Power BI ler sempre o mesmo caminho):
    Por loja        uma linha por loja x coleção, com o total de cada loja e o total da rede
    Peças           matriz loja x coleção (peças), com totais
    Valor           matriz loja x coleção (R$ a preço de venda), com totais
    Base            tabela "limpa" (sem linhas de total), para o Power BI
    NOTAS           regras do relatório

Regras:
    - Estoque = posição atual do Microvix (fato_estoque, última extração), sem filtro de coleção.
    - Saldo negativo conta como zero (como no gold.py).
    - Toda coleção aparece para toda loja (produto cartesiano loja x coleção), zerada quando a loja não tem
      estoque dela. Entram todas as coleções do cadastro, inclusive as sem nenhuma peça na rede (listadas
      também na aba NOTAS).
    - Coleção = dim_produto.colecao (já com as correções de ref/colecoes_corrigidas.csv). Produto sem coleção
      vai para "(sem coleção)". Ordem: coleção mais recente primeiro (maior id_colecao).
    - Valor = peças x preço de venda atual da loja (fato_estoque.preco_venda), o mesmo critério de preço
      dos outros relatórios (todos em valor de venda). O valor a custo (custo médio) vem numa coluna à parte.
"""
import argparse
import datetime as dt
import sys

import duckdb
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from caminhos import CURATED, RAW, pasta_relatorio, relativo
from log_etapa import ativar_detalhe, aviso, detalhe, titulo

PASTA = "estoque_loja_colecao"
ARQUIVO = "06_estoque_loja_colecao.xlsx"
SEM_COLECAO = "(sem coleção)"
TOTAL_LOJA = "Total da loja"
TOTAL_REDE = "TOTAL DA REDE"


# ---------------------------------------------------------------------
# Cálculo (sem I/O, testado em tests/test_estoque_loja_colecao.py)
# ---------------------------------------------------------------------
def montar(estoque: pd.DataFrame, produtos: pd.DataFrame, lojas: pd.DataFrame) -> dict:
    """estoque: cnpj, cod_produto, estoque, preco_venda, custo_medio (fato_estoque)
    produtos: cod_produto, colecao, id_colecao (dim_produto)
    lojas: cnpj, codigo_loja, loja (dim_loja)
    Devolve {"base": loja x coleção, "colecoes": ordem, "zeradas": coleções sem estoque, "conferencia": dict}."""
    e = estoque.merge(produtos[["cod_produto", "colecao", "id_colecao"]], on="cod_produto", how="left")
    e["colecao"] = e["colecao"].where(e["colecao"].notna() & (e["colecao"].astype(str).str.strip() != ""),
                                      SEM_COLECAO)
    e["pecas"] = e["estoque"].fillna(0).clip(lower=0)
    tem = e["pecas"] > 0
    e["valor"] = e["pecas"] * e["preco_venda"].fillna(0)
    e["valor_custo"] = e["pecas"] * e["custo_medio"].fillna(0)

    conf = {
        "saldos_negativos": int((e["estoque"] < 0).sum()),
        "pecas_negativas_ignoradas": float(-e.loc[e["estoque"] < 0, "estoque"].sum()),
        "pecas_sem_preco": float(e.loc[tem & ~(e["preco_venda"] > 0), "pecas"].sum()),
        "pecas_sem_custo": float(e.loc[tem & ~(e["custo_medio"] > 0), "pecas"].sum()),
        "pecas_sem_cadastro": float(e.loc[tem & ~e["cod_produto"].isin(produtos["cod_produto"]), "pecas"].sum()),
        "pecas_sem_colecao": float(e.loc[tem & (e["colecao"] == SEM_COLECAO), "pecas"].sum()),
    }

    # lojas: as do cadastro + algum CNPJ com estoque que não esteja nele (não some do total)
    lj = lojas[["cnpj", "codigo_loja", "loja"]].copy()
    fora = sorted(set(e.loc[tem, "cnpj"]) - set(lj["cnpj"]))
    conf["cnpjs_fora_do_cadastro"] = fora
    if fora:
        lj = pd.concat([lj, pd.DataFrame({"cnpj": fora, "codigo_loja": 9999,
                                          "loja": [f"(loja não cadastrada {c})" for c in fora]})])
    lj = lj.sort_values(["codigo_loja", "loja"]).reset_index(drop=True)

    # coleções: todas as do cadastro (mesmo sem estoque na rede); mais recente primeiro.
    # "(sem coleção)" só entra se tiver estoque, no fim.
    cad = produtos[produtos["colecao"].notna() & (produtos["colecao"].astype(str).str.strip() != "")]
    ids = cad.groupby("colecao")["id_colecao"].max()
    por_col = e.groupby("colecao")["pecas"].sum()
    colecoes = list(ids.index) + ([SEM_COLECAO] if por_col.get(SEM_COLECAO, 0) > 0 else [])
    colecoes.sort(key=lambda c: (c == SEM_COLECAO, -(ids.get(c) if pd.notna(ids.get(c)) else -1), c))
    zeradas = [c for c in colecoes if por_col.get(c, 0) <= 0]

    agg = e.groupby(["cnpj", "colecao"], as_index=False)[["pecas", "valor", "valor_custo"]].sum()
    grade = lj.merge(pd.DataFrame({"colecao": colecoes}), how="cross")
    base = grade.merge(agg, on=["cnpj", "colecao"], how="left")
    base[["pecas", "valor", "valor_custo"]] = base[["pecas", "valor", "valor_custo"]].fillna(0)
    base["id_colecao"] = base["colecao"].map(ids)
    tot_loja = base.groupby("cnpj")["pecas"].transform("sum")
    base["pct_pecas_loja"] = (base["pecas"] / tot_loja.where(tot_loja > 0)).fillna(0)
    base["ordem_colecao"] = base["colecao"].map({c: i for i, c in enumerate(colecoes)})
    base = base.sort_values(["codigo_loja", "loja", "ordem_colecao"]).reset_index(drop=True)

    conf["pecas_total"] = float(e.loc[tem, "pecas"].sum())
    conf["valor_total"] = float(e.loc[tem, "valor"].sum())
    return {"base": base, "lojas": lj, "colecoes": colecoes, "zeradas": zeradas, "conferencia": conf}


def por_loja(base: pd.DataFrame) -> pd.DataFrame:
    """Aba de leitura: blocos por loja com a linha 'Total da loja' e, no fim, o total da rede."""
    cols = ["loja", "colecao", "pecas", "pct_pecas_loja", "valor", "valor_custo"]
    partes = []
    for _, g in base.groupby(["codigo_loja", "loja"], sort=False):
        partes.append(g[cols])
        partes.append(pd.DataFrame([{"loja": g["loja"].iat[0], "colecao": TOTAL_LOJA,
                                     "pecas": g["pecas"].sum(), "pct_pecas_loja": 1.0 if g["pecas"].sum() else 0.0,
                                     "valor": g["valor"].sum(), "valor_custo": g["valor_custo"].sum()}]))
    partes.append(pd.DataFrame([{"loja": TOTAL_REDE, "colecao": "", "pecas": base["pecas"].sum(),
                                 "pct_pecas_loja": None, "valor": base["valor"].sum(),
                                 "valor_custo": base["valor_custo"].sum()}]))
    return pd.concat(partes, ignore_index=True)


def matriz(base: pd.DataFrame, colecoes: list, valor: str) -> pd.DataFrame:
    """Loja nas linhas, coleção nas colunas (na ordem do relatório), com coluna e linha de total."""
    m = (base.pivot_table(index=["codigo_loja", "loja"], columns="colecao", values=valor, aggfunc="sum",
                          sort=False)
         .reindex(columns=colecoes).fillna(0).reset_index(level=0, drop=True))
    m["Total"] = m.sum(axis=1)
    m.loc[TOTAL_REDE] = m.sum()
    return m.reset_index().rename(columns={"loja": "Loja"})


# ---------------------------------------------------------------------
# Excel (mesmo visual do gold.py: nota na linha 1, cabeçalho roxo na linha 3)
# ---------------------------------------------------------------------
FMT = {"R$": 'R$ #,##0.00', "qtd": '#,##0', "pct": '0.0%'}
FONTE = "Arial"
CAB_FONT = Font(name=FONTE, bold=True, color="FFFFFF")
CAB_FILL = PatternFill("solid", fgColor="4A2C5E")
TOTAL_FILL = PatternFill("solid", fgColor="E8E0EE")
REDE_FILL = PatternFill("solid", fgColor="C9B8D6")


def _aba(wb, nome, df, fmts, nota, totais=None):
    """totais: lista (mesmo tamanho do df) com None, 'loja' ou 'rede' para destacar as linhas de total."""
    ws = wb.create_sheet(nome)
    ws["A1"] = nota
    ws["A1"].font = Font(name=FONTE, italic=True, color="666666")
    for j, col in enumerate(df.columns, start=1):
        c = ws.cell(row=3, column=j, value=str(col))
        c.font, c.fill = CAB_FONT, CAB_FILL
        c.alignment = Alignment(wrap_text=True, vertical="center")
        larg = max([len(str(col))] + [len(f"{v:,.2f}" if isinstance(v, float) else str(v))
                                      for v in df[col].head(500)]) + 2
        ws.column_dimensions[get_column_letter(j)].width = min(max(larg, 10), 40)
    fmt_col = [FMT.get(fmts.get(c, "")) for c in df.columns]
    for i, linha in enumerate(df.itertuples(index=False), start=4):
        tipo = totais[i - 4] if totais else None
        for j, v in enumerate(linha, start=1):
            cel = ws.cell(row=i, column=j, value=None if pd.isna(v) else v)
            cel.font = Font(name=FONTE, bold=tipo is not None)
            if tipo:
                cel.fill = REDE_FILL if tipo == "rede" else TOTAL_FILL
            if fmt_col[j - 1]:
                cel.number_format = fmt_col[j - 1]
    ws.freeze_panes = "C4" if nome == "Por loja" else "B4"
    if len(df) and not totais:
        ws.auto_filter.ref = f"A3:{get_column_letter(len(df.columns))}{len(df) + 3}"
    return ws


def gravar(caminho, res, nota, notas_txt):
    base, colecoes = res["base"], res["colecoes"]
    wb = Workbook()
    wb.remove(wb.active)

    pl = por_loja(base)
    marca = ["rede" if l == TOTAL_REDE else "loja" if c == TOTAL_LOJA else None
             for l, c in zip(pl["loja"], pl["colecao"])]
    pl = pl.rename(columns={"loja": "Loja", "colecao": "Coleção", "pecas": "Peças",
                            "pct_pecas_loja": "% das peças da loja", "valor": "Valor (R$, preço de venda)",
                            "valor_custo": "Valor a custo (R$)"})
    _aba(wb, "Por loja", pl, {"Peças": "qtd", "% das peças da loja": "pct",
                              "Valor (R$, preço de venda)": "R$", "Valor a custo (R$)": "R$"}, nota, marca)

    for nome, col, f in [("Peças", "pecas", "qtd"), ("Valor", "valor", "R$")]:
        m = matriz(base, colecoes, col)
        marca = [None] * (len(m) - 1) + ["rede"]
        ws = _aba(wb, nome, m, {c: f for c in m.columns if c != "Loja"},
                  nota + (" · valor a preço de venda" if col == "valor" else ""), marca)
        tot = m.columns.get_loc("Total") + 1
        for i in range(4, len(m) + 4):
            ws.cell(row=i, column=tot).font = Font(name=FONTE, bold=True)

    b = base[["codigo_loja", "loja", "colecao", "id_colecao", "pecas", "pct_pecas_loja", "valor",
              "valor_custo"]].rename(columns={
        "codigo_loja": "Código da loja", "loja": "Loja", "colecao": "Coleção", "id_colecao": "ID coleção",
        "pecas": "Peças", "pct_pecas_loja": "% das peças da loja", "valor": "Valor (R$, preço de venda)",
        "valor_custo": "Valor a custo (R$)"})
    _aba(wb, "Base", b, {"Peças": "qtd", "% das peças da loja": "pct", "Valor (R$, preço de venda)": "R$",
                         "Valor a custo (R$)": "R$"}, nota)

    ws = wb.create_sheet("NOTAS")
    ws.column_dimensions["A"].width = 120
    for i, t in enumerate(notas_txt, start=1):
        c = ws.cell(row=i, column=1, value=t)
        c.font = Font(name=FONTE, bold=(i == 1))
        c.alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(caminho)


def textos_notas(res, nota) -> list:
    c = res["conferencia"]
    fmt = lambda x: f"{x:,.0f}".replace(",", ".")
    linhas = [
        "Estoque por loja e coleção: como ler",
        nota,
        "",
        "O que é: a posição de estoque atual de cada loja (saldo do Microvix na última extração), somada por coleção.",
        "Toda coleção aparece para toda loja; quando a loja não tem estoque da coleção, a linha sai zerada.",
        "Entram todas as coleções do cadastro de produtos, inclusive as que não têm nenhuma peça na rede "
        "(zeradas em todas as lojas; lista no fim desta aba).",
        "Ordem das coleções: da mais recente para a mais antiga (pelo ID da coleção no Microvix). "
        f"Produto sem coleção no cadastro aparece como \"{SEM_COLECAO}\", no fim.",
        "A coleção é a do cadastro do produto, com as correções manuais de ref/colecoes_corrigidas.csv.",
        "",
        "Valor: peças x preço de venda atual da peça na loja (preço do cadastro de estoque do Microvix, sem "
        "desconto de venda). Foi escolhido o preço de venda porque todos os outros relatórios (faturamento, "
        "preço médio, preço de tabela) estão em valor de venda; assim os números conversam entre si.",
        "Valor a custo: peças x custo médio do Microvix, numa coluna à parte, para quem quiser ver o capital "
        "empatado em estoque.",
        "Saldo negativo no Microvix (erro de lançamento) conta como zero peças, como nos demais relatórios.",
        "",
        "Abas: Por loja (blocos por loja com o total da loja e, no fim, o total da rede) · Peças e Valor "
        "(matriz loja x coleção com totais) · Base (mesmos números sem linhas de total, para o Power BI).",
        "",
        "Conferências desta rodada:",
        f"  Peças em estoque na rede: {fmt(c['pecas_total'])} · valor a preço de venda: R$ {fmt(c['valor_total'])}",
        f"  Saldos negativos tratados como zero: {fmt(c['saldos_negativos'])} produto x loja "
        f"({fmt(c['pecas_negativas_ignoradas'])} peças)",
        f"  Peças sem preço de venda (entram com valor zero): {fmt(c['pecas_sem_preco'])}",
        f"  Peças sem custo médio (entram com custo zero): {fmt(c['pecas_sem_custo'])}",
        f"  Peças sem coleção no cadastro: {fmt(c['pecas_sem_colecao'])} "
        f"(das quais sem cadastro de produto: {fmt(c['pecas_sem_cadastro'])})",
    ]
    if c["cnpjs_fora_do_cadastro"]:
        linhas.append(f"  CNPJs com estoque fora de ref/lojas.csv: {', '.join(c['cnpjs_fora_do_cadastro'])}")
    linhas += ["", f"Coleções sem estoque na rede (aparecem zeradas em todas as lojas): {len(res['zeradas'])}"]
    linhas += [f"  {z}" for z in res["zeradas"]]
    return linhas


def data_extracao(con) -> str | None:
    try:
        v = con.sql(f"""select max(_extraido_em) from read_parquet(
            '{RAW.as_posix()}/LinxProdutosDetalhes/**/*.parquet', union_by_name = true)""").fetchall()[0][0]
        return pd.Timestamp(v).strftime("%d/%m/%Y %H:%M") if v else None
    except Exception:  # sem raw (ex.: só a curated copiada): segue sem a data
        return None


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--detalhe", action="store_true", help="mostra as conferências no console")
    args = ap.parse_args(argv)
    ativar_detalhe(args.detalhe)

    con = duckdb.connect()
    ler = lambda t: con.sql(f"select * from read_parquet('{(CURATED / t).as_posix()}.parquet')").df()
    estoque = ler("fato_estoque")
    produtos = ler("dim_produto")[["cod_produto", "colecao", "id_colecao"]]
    lojas = ler("dim_loja")

    res = montar(estoque, produtos, lojas)
    extr = data_extracao(con)
    nota = ("Estoque atual por loja e coleção" + (f" · posição do Microvix em {extr}" if extr else "")
            + f" · gerado em {dt.datetime.now():%d/%m/%Y %H:%M}")

    c = res["conferencia"]
    base = res["base"]
    if abs(base["pecas"].sum() - c["pecas_total"]) > 0.5:
        print(f"ERRO: total de peças do relatório ({base['pecas'].sum():,.0f}) difere do estoque "
              f"({c['pecas_total']:,.0f})")
        return 1
    if c["cnpjs_fora_do_cadastro"]:
        aviso(f"estoque em CNPJ fora de ref/lojas.csv: {', '.join(c['cnpjs_fora_do_cadastro'])}")
    if c["pecas_sem_preco"]:
        aviso(f"{c['pecas_sem_preco']:,.0f} peças em estoque sem preço de venda (valor zero no relatório)")

    titulo("Conferências")
    detalhe("\n".join(f"  {k}: {v}" for k, v in c.items()))
    titulo("Peças por loja")
    detalhe(base.groupby("loja", sort=False)[["pecas", "valor"]].sum().to_string())

    caminho = pasta_relatorio(PASTA) / ARQUIVO
    gravar(caminho, res, nota, textos_notas(res, nota))
    print(f"gravado: {relativo(caminho)} ({len(res['lojas'])} lojas x {len(res['colecoes'])} coleções · "
          f"{c['pecas_total']:,.0f} peças · R$ {c['valor_total']:,.2f})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
