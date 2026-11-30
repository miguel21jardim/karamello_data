"""Ranking top 20 de produtos da coleção atual (venda acumulada da coleção inteira), um PDF por loja.

Pedido (30/11/2026): o ranking de produtos (top 20 da coleção atual) separado por loja, um PDF por loja.

Regras (as mesmas do 01_ranking_produtos.xlsx do gold.py, aplicadas a cada loja):
- Coleção atual = maior id_colecao entre as coleções que venderam nos últimos 30 dias (--colecao força).
- Período = coleção inteira: todas as vendas da coleção, da primeira venda até o último dia com venda.
  (Diferente do 01_ranking_produtos.xlsx, que olha só o mês corrente: pedido de 30/11/2026.)
- Top 20 referências por peças vendidas (líquidas de devolução) NA LOJA; empate: maior faturamento,
  depois referência. Só entra quem tem venda líquida > 0.
- Estoque atual = saldo de hoje da referência NA LOJA (soma dos SKUs com saldo positivo).

Visual: o mesmo dos PDFs do pipeline (aplicar_layout / converter_pdf / publicar do pdf_relatorios.py),
uma página A4 retrato por loja. Não entra no pipeline: roda sob demanda.

Uso:
    python adhoc/2026-11-30_ranking_produtos_por_loja_pdf.py
    python adhoc/2026-11-30_ranking_produtos_por_loja_pdf.py --colecao "VERAO 26" --sem-loja "1 - Matriz"

Saída: adhoc/saidas/2026-11-30_ranking_produtos_colecao_por_loja/ranking_produtos_colecao_<loja>_AAAA-MM-DD.pdf
"""
import argparse
import datetime as dt
import sys
import tempfile
import unicodedata
from pathlib import Path

import duckdb
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

ADHOC = Path(__file__).resolve().parent
RAIZ = ADHOC.parent
sys.path.insert(0, str(RAIZ))
from pdf_relatorios import (PADRAO_RELATORIO, ErroPDF, aplicar_layout, converter_pdf,  # noqa: E402
                            localizar_soffice, publicar)
from regras_ranking import TOP_N, top_mensal  # noqa: E402

ap = argparse.ArgumentParser()
ap.add_argument("--colecao", help="força a coleção (texto igual ao desc_colecao do Microvix)")
ap.add_argument("--saida", default=str(ADHOC / "saidas" / "2026-11-30_ranking_produtos_colecao_por_loja"))
ap.add_argument("--sem-loja", nargs="*", default=[], help='lojas que ficam de fora, ex.: "1 - Matriz"')
args = ap.parse_args()

CUR, RAW = RAIZ / "data" / "curated", RAIZ / "data" / "raw"
JANELA_DIAS = 30
SAIDA = Path(args.saida)

con = duckdb.connect()
for t in ["fato_vendas", "fato_estoque", "dim_produto", "dim_loja"]:
    con.sql(f"create view {t} as select * from read_parquet('{(CUR / t).as_posix()}.parquet')")
# linha do produto vem da raw (versão mais recente), como no gold.py
con.sql(f"""
create view prod_extra as
select try_cast(cod_produto as bigint) as cod_produto,
       coalesce(nullif(trim(desc_linha), ''), '(sem linha)') as linha
from read_parquet('{RAW.as_posix()}/LinxProdutos/**/*.parquet', union_by_name = true)
qualify row_number() over (partition by cod_produto
                           order by try_cast("timestamp" as bigint) desc, _extraido_em desc) = 1
""")

DATA_REF = con.sql("select max(data) from fato_vendas").fetchall()[0][0]
INI_JANELA = DATA_REF - dt.timedelta(days=JANELA_DIAS - 1)
if args.colecao:
    COLECAO = args.colecao.strip()
else:
    COLECAO = con.sql(f"""
    select p.colecao from fato_vendas f join dim_produto p using (cod_produto)
    where f.data >= DATE '{INI_JANELA}' and p.colecao is not null
    order by p.id_colecao desc nulls last limit 1""").fetchall()[0][0]

con.sql(f"""
create view sku as
select p.cod_produto, coalesce(p.referencia, '(sem referência)') as referencia, p.nome, x.linha
from dim_produto p left join prod_extra x using (cod_produto)
where p.colecao = '{COLECAO.replace("'", "''")}'
""")
PER_INI = con.sql("select min(data) from fato_vendas join sku using (cod_produto)").fetchall()[0][0]
PER_FIM = DATA_REF
print(f"Coleção: {COLECAO} · vendas de {PER_INI:%d/%m/%Y} a {PER_FIM:%d/%m/%Y}")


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
    return pref.strip() or nomes[0]


skus = con.sql("select * from sku").df()
ATTR = pd.concat([
    skus.groupby("referencia")["nome"].apply(lambda s: nome_base(list(s))).rename("produto"),
    skus.groupby("referencia")["linha"].agg(lambda s: s.mode().iat[0] if s.notna().any() else None).rename("linha"),
], axis=1).reset_index()

base = con.sql(f"""
with v as (
    select f.cnpj, s.referencia, sum(f.quantidade) as pecas, sum(f.valor_liquido) as faturamento
    from fato_vendas f join sku s using (cod_produto)
    group by all
), e as (
    select e.cnpj, s.referencia, sum(greatest(e.estoque, 0)) as estoque
    from fato_estoque e join sku s using (cod_produto) group by all
)
select l.loja, l.codigo_loja, v.referencia, v.pecas, v.faturamento, coalesce(e.estoque, 0) as estoque
from v join dim_loja l using (cnpj) left join e using (cnpj, referencia)
""").df().merge(ATTR, on="referencia", how="left")

COLUNAS = ["Rank", "Referência", "Produto", "Linha", "Peças vendidas", "Faturamento líquido (R$)",
           "Estoque atual na loja"]
FORMATOS = {"Peças vendidas": "#,##0", "Faturamento líquido (R$)": "R$ #,##0.00",
            "Estoque atual na loja": "#,##0"}
CFG = {**PADRAO_RELATORIO, "titulo": None, "fonte_pt": 10, "repetir_linhas": "1:3",
       "colunas": {
           "Rank": {"largura": 6, "alinhamento": "centro"},
           "Referência": {"largura": 11, "alinhamento": "centro"},
           "Produto": {"largura": 34, "quebrar_linha": True},
           "Linha": 18,
           "Peças vendidas": 9,
           "Faturamento líquido (R$)": {"largura": 14, "alinhamento": "direita"},
           "Estoque atual na loja": 9,
       }}
CAB_FONT = Font(name="Arial", bold=True, color="FFFFFF")
CAB_FILL = PatternFill("solid", fgColor="4A2C5E")
TOT_FILL = PatternFill("solid", fgColor="EDE7F1")


def sem_acento(txt):
    return "".join(c for c in unicodedata.normalize("NFKD", txt) if not unicodedata.combining(c))


def montar_xlsx(loja, top, total_loja, destino):
    """Planilha no layout do gold (nota na linha 1, cabeçalho na 3) para o aplicar_layout."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Ranking"
    ws["A1"] = (f"{loja} · coleção {COLECAO} · top {TOP_N} por peças vendidas na coleção inteira "
                f"({PER_INI:%d/%m/%Y} a {PER_FIM:%d/%m/%Y})")
    ws["A2"] = (f"Vendas líquidas de devolução; empate: maior faturamento; estoque = saldo atual da loja. "
                f"Top {len(top)} = {top['Peças vendidas'].sum():.0f} de {total_loja:.0f} peças da coleção na loja.")
    for j, col in enumerate(COLUNAS, start=1):
        c = ws.cell(3, j, col)
        c.font, c.fill = CAB_FONT, CAB_FILL
    i = 3
    for i, row in enumerate(top[COLUNAS].itertuples(index=False), start=4):
        for j, (col, v) in enumerate(zip(COLUNAS, row), start=1):
            if pd.isna(v):
                v = None
            elif col in ("Peças vendidas", "Estoque atual na loja", "Rank"):
                v = int(v)
            c = ws.cell(i, j, v)
            if col in FORMATOS:
                c.number_format = FORMATOS[col]
    i += 1
    totais = {"Rank": "Total", "Peças vendidas": int(top["Peças vendidas"].sum()),
              "Faturamento líquido (R$)": float(top["Faturamento líquido (R$)"].sum()),
              "Estoque atual na loja": int(top["Estoque atual na loja"].sum())}
    for j, col in enumerate(COLUNAS, start=1):
        c = ws.cell(i, j, totais.get(col))
        c.font, c.fill = Font(name="Arial", bold=True), TOT_FILL
        if col in FORMATOS:
            c.number_format = FORMATOS[col]
    wb.save(destino)


agora = dt.datetime.now()
soffice = localizar_soffice()
lojas = (base[["codigo_loja", "loja"]].drop_duplicates().sort_values("codigo_loja")["loja"].tolist())
lojas = [l for l in lojas if l not in args.sem_loja]
print(f"Lojas: {', '.join(lojas)}" + (f"  (fora: {', '.join(args.sem_loja)})" if args.sem_loja else ""))

with tempfile.TemporaryDirectory(prefix="karamello_pdf_") as tmp:
    tmp = Path(tmp)
    for loja in lojas:
        df = base[base["loja"] == loja]
        top = top_mensal(df, pecas="pecas", faturamento="faturamento").rename(columns={
            "rank": "Rank", "referencia": "Referência", "produto": "Produto", "linha": "Linha",
            "pecas": "Peças vendidas", "faturamento": "Faturamento líquido (R$)",
            "estoque": "Estoque atual na loja"})
        nome = sem_acento(loja).replace(" - ", "_").replace(" ", "_")
        xlsx = tmp / f"ranking_produtos_colecao_{nome}.xlsx"
        montar_xlsx(loja, top, df.loc[df["pecas"] > 0, "pecas"].sum(), xlsx)
        wb = load_workbook(xlsx)
        avisos = []
        aplicar_layout(wb.active, {**CFG, "titulo": f"Karamello · Ranking de Produtos da Coleção · {loja}"},
                       agora, avisos)
        ws = wb.active
        ws.page_setup.orientation = "portrait"   # uma página A4 em pé por loja
        ws.page_setup.fitToHeight = 1
        ws.page_margins.left = ws.page_margins.right = 0.4
        ws.page_margins.top = ws.page_margins.bottom = 0.6
        wb.save(xlsx)
        for a in avisos:
            print(f"  aviso: {a}")
        try:
            pdf = converter_pdf(soffice, xlsx, tmp)
            destino = SAIDA / f"{xlsx.stem}_{agora:%Y-%m-%d}.pdf"
            publicar(pdf, destino)
        except ErroPDF as e:
            print(f"  ERRO em {loja}: {e}")
            continue
        print(f"  {destino.name}  ({len(top)} referências, {top['Peças vendidas'].sum():.0f} peças)")
print(f"Pasta: {SAIDA}")
