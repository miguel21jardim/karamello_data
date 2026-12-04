"""Quantas peças de coleções que não são a atual cada loja tem em estoque.

Pergunta (04/12/2026): por loja, quantas peças de coleções anteriores ainda estão em estoque. Excel e PDF.
Versão enxuta (só peças) do 2026-11-17_estoque_colecoes_anteriores.py, que abre por referência com preços.

Regras (as mesmas do ad hoc de 17/11):
- Fonte: fato_estoque (saldo atual da última carga) + dim_produto + dim_loja.
- Coleção atual = maior id_colecao entre as coleções que venderam nos últimos 30 dias (regra do gold.py).
  Coleções mais novas que a atual (cadastradas, ainda sem venda) também ficam de fora: não são "anteriores".
- Peças = soma dos SKUs com saldo positivo. SKUs negativos ficam fora da soma e são contados à parte.
- Todas as lojas, Matriz incluída (aparece como linha própria e o total sem ela também é mostrado).

Saídas: adhoc/saidas/2026-12-04_pecas_colecoes_anteriores_por_loja/
    pecas_colecoes_anteriores_por_loja_AAAA-MM-DD.xlsx  (Por loja, Loja x coleção, Loja x categoria, Detalhe, Notas)
    pecas_colecoes_anteriores_por_loja_AAAA-MM-DD.pdf   (A4 paisagem: Por loja, Loja x categoria e Detalhe)

Uso:
    python adhoc/2026-12-04_pecas_colecoes_anteriores_por_loja.py [--dados C:/.../data] [--colecao "NOME"] [--sem-pdf]
"""
import argparse
import datetime as dt
import sys
import tempfile
from pathlib import Path

import duckdb
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ADHOC = Path(__file__).resolve().parent
RAIZ = ADHOC.parent
sys.path.insert(0, str(RAIZ))
from pdf_relatorios import PADRAO_RELATORIO, aplicar_layout, converter_pdf, localizar_soffice, publicar  # noqa: E402

ap = argparse.ArgumentParser()
ap.add_argument("--dados", default=str(RAIZ / "data"), help="pasta data/ do pipeline")
ap.add_argument("--saida", default=str(ADHOC / "saidas" / "2026-12-04_pecas_colecoes_anteriores_por_loja"))
ap.add_argument("--colecao", help="força a coleção atual (texto igual ao desc_colecao)")
ap.add_argument("--sem-pdf", action="store_true")
args = ap.parse_args()

CUR = Path(args.dados) / "curated"
SAIDA = Path(args.saida)
SAIDA.parent.mkdir(parents=True, exist_ok=True)
SAIDA.mkdir(exist_ok=True)
HOJE = dt.date.today()
AGORA = dt.datetime.now()
NOME = f"pecas_colecoes_anteriores_por_loja_{HOJE:%Y-%m-%d}"

con = duckdb.connect()
for t in ["fato_vendas", "fato_estoque", "dim_produto", "dim_loja"]:
    con.sql(f"create view {t} as select * from read_parquet('{(CUR / t).as_posix()}.parquet')")
DATA_CARGA = dt.datetime.fromtimestamp((CUR / "fato_estoque.parquet").stat().st_mtime)

# ---------- coleção atual (regra do gold.py) ----------
DATA_REF = con.execute("select max(data) from fato_vendas").fetchone()[0]
if args.colecao:
    COLECAO = args.colecao.strip()
    ID_ATUAL = con.execute("select max(id_colecao) from dim_produto where colecao = ?", [COLECAO]).fetchone()[0]
    if ID_ATUAL is None:
        sys.exit(f"Coleção não encontrada: {COLECAO}")
else:
    COLECAO, ID_ATUAL = con.execute(f"""
    select p.colecao, p.id_colecao from fato_vendas f join dim_produto p using (cod_produto)
    where f.data >= DATE '{DATA_REF - dt.timedelta(days=29)}' and p.colecao is not null
    order by p.id_colecao desc nulls last limit 1""").fetchone()
print(f"Coleção atual: {COLECAO} (id {ID_ATUAL}) · última venda {DATA_REF:%d/%m/%Y}")

# ---------- base SKU x loja ----------
con.execute(f"""
create temp table base as
select l.codigo_loja, l.loja, e.cod_produto, e.estoque,
       p.referencia,
       -- nome do modelo: o cadastro termina com "COR TAMANHO"; tira esse sufixo
       case when p.nome like '% ' || p.cor || ' ' || p.tamanho
            then rtrim(left(p.nome, length(p.nome) - length(p.cor) - length(p.tamanho) - 2))
            else p.nome end as nome, p.categoria, p.colecao, p.id_colecao,
       case when p.cod_produto is null then 'sem_cadastro'
            when p.id_colecao = {ID_ATUAL} then 'atual'
            when p.id_colecao > {ID_ATUAL} then 'futura'
            else 'anterior' end as grupo
from fato_estoque e
left join dim_produto p using (cod_produto)
join dim_loja l using (cnpj)
where e.estoque <> 0
""")
# id_colecao nulo com cadastro cairia em 'anterior'; confere que não existe
n_sem_col = con.execute("select count(*) from base where grupo = 'anterior' and id_colecao is null").fetchone()[0]

lojas = con.execute("select loja from dim_loja order by codigo_loja").df()["loja"].tolist()
colecoes = con.execute("""select colecao from base where grupo = 'anterior' and estoque > 0
                          group by colecao order by min(id_colecao) desc, colecao""").df()["colecao"].tolist()

# ---------- por loja (tabela principal) ----------
pl = con.execute("""
select loja, codigo_loja,
       sum(estoque) filter (where grupo = 'anterior' and estoque > 0)  as ant,
       count(distinct referencia) filter (where grupo = 'anterior' and estoque > 0) as refs,
       sum(estoque) filter (where grupo = 'atual' and estoque > 0)     as atual,
       sum(estoque) filter (where estoque > 0)                          as total,
       count(*) filter (where grupo = 'anterior' and estoque < 0)      as neg_skus,
       sum(estoque) filter (where grupo = 'anterior' and estoque < 0)  as neg_pecas
from base group by all order by codigo_loja
""").df().set_index("loja").reindex(lojas).fillna(0)
piv = (con.execute("select loja, colecao, sum(estoque) p from base where grupo='anterior' and estoque>0 group by all")
       .df().pivot(index="loja", columns="colecao", values="p").reindex(index=lojas, columns=colecoes).fillna(0))

por_loja = pd.DataFrame({"Loja": lojas})
for c in colecoes:
    por_loja[c] = piv[c].values
por_loja["Peças de coleções anteriores"] = pl["ant"].values
por_loja["Referências"] = pl["refs"].values
por_loja[f"Peças da coleção atual ({COLECAO})"] = pl["atual"].values
por_loja["Estoque total (peças)"] = pl["total"].values
num = [c for c in por_loja.columns if c != "Loja"]
por_loja[num] = por_loja[num].astype(int)
por_loja["% do estoque da loja"] = por_loja["Peças de coleções anteriores"] / por_loja["Estoque total (peças)"].where(
    por_loja["Estoque total (peças)"] > 0)
refs_total = con.execute("select count(distinct referencia) from base where grupo='anterior' and estoque>0").fetchone()[0]
refs_sem_matriz = con.execute("""select count(distinct referencia) from base
                                 where grupo='anterior' and estoque>0 and codigo_loja <> 1""").fetchone()[0]


def linha_total(df, rotulo, filtro, refs):
    t = df.loc[filtro, num].sum().astype(object)
    t["Referências"] = refs          # distintas, não soma das lojas
    t["Loja"] = rotulo
    t["% do estoque da loja"] = t["Peças de coleções anteriores"] / t["Estoque total (peças)"]
    return t


sem_matriz = linha_total(por_loja, "Total lojas (sem Matriz)", por_loja["Loja"] != "1 - Matriz", refs_sem_matriz)
total = linha_total(por_loja, "Total geral", slice(None), refs_total)
por_loja = pd.concat([por_loja, pd.DataFrame([sem_matriz, total])], ignore_index=True)

# ---------- loja x categoria e detalhe por referência ----------
cats = con.execute("""select loja, coalesce(categoria, '(sem categoria)') categoria, sum(estoque)::int p
                      from base where grupo='anterior' and estoque>0 group by all""").df()
ordem_cat = cats.groupby("categoria")["p"].sum().sort_values(ascending=False).index.tolist()
loja_cat = (cats.pivot(index="loja", columns="categoria", values="p").reindex(index=lojas, columns=ordem_cat)
            .fillna(0).astype(int))
loja_cat["Total"] = loja_cat.sum(axis=1)
loja_cat.loc["Total geral"] = loja_cat.sum()
loja_cat = loja_cat.reset_index().rename(columns={"index": "Loja", "loja": "Loja"})

loja_col = por_loja.loc[:len(lojas) - 1, ["Loja"] + colecoes + ["Peças de coleções anteriores"]].copy()
loja_col = loja_col.melt(id_vars="Loja", value_vars=colecoes, var_name="Coleção", value_name="Peças")
loja_col = loja_col[loja_col["Peças"] > 0]

detalhe = con.execute("""
select loja as "Loja", colecao as "Coleção", referencia as "Referência", min(nome) as "Produto",
       min(categoria) as "Categoria", sum(estoque)::int as "Peças",
       count(distinct cod_produto)::int as "SKUs (cor × tamanho)"
from base where grupo = 'anterior' and estoque > 0
group by loja, colecao, referencia
order by min(codigo_loja), min(id_colecao) desc, "Peças" desc, referencia
""").df()

futuras = con.execute("""select colecao, sum(estoque)::int p from base where grupo='futura' and estoque>0
                         group by colecao""").df()
sem_cad = con.execute("select count(*), coalesce(sum(estoque),0)::int from base where grupo='sem_cadastro'").fetchone()
neg_skus, neg_pecas = int(pl["neg_skus"].sum()), int(pl["neg_pecas"].sum())

# ---------- Excel ----------
FONTE = "Arial"
ROXO, LILAS = "4A2C5E", "EDE7F1"
F_TIT = Font(name=FONTE, size=12, bold=True, color=ROXO)
F_NOTA = Font(name=FONTE, size=9, italic=True, color="666666")
F_CAB = Font(name=FONTE, size=10, bold=True, color="FFFFFF")
F_TXT = Font(name=FONTE, size=10)
F_TOT = Font(name=FONTE, size=10, bold=True)
FILL_CAB = PatternFill("solid", fgColor=ROXO)
FILL_TOT = PatternFill("solid", fgColor=LILAS)
FILL_DEST = PatternFill("solid", fgColor="F6F2F9")
BORDA_TOT = Border(top=Side(style="thin", color=ROXO))
NOTA = (f"Estoque da carga de {DATA_CARGA:%d/%m/%Y %H:%M} · coleção atual: {COLECAO} (fora) · "
        f"peças = SKUs com saldo positivo · gerado em {AGORA:%d/%m/%Y %H:%M}")
COL_DESTAQUE = "Peças de coleções anteriores"


def fmt(col):
    if col.startswith("%"):
        return "0.0%"
    return "#,##0"


def escrever(ws, df, lin, n_tot=0, larg=None, destaque=None):
    """Cabeçalho na linha `lin`; as últimas `n_tot` linhas saem como total. Devolve a próxima linha livre."""
    for j, col in enumerate(df.columns, 1):
        c = ws.cell(lin, j, col)
        c.font, c.fill = F_CAB, FILL_CAB
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[lin].height = 42
    for i, row in enumerate(df.itertuples(index=False), lin + 1):
        tot = i > lin + len(df) - n_tot
        for j, (col, v) in enumerate(zip(df.columns, row), 1):
            v = None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)
            c = ws.cell(i, j, v)
            c.font = F_TOT if (tot or col == destaque) else F_TXT
            if tot:
                c.fill, c.border = FILL_TOT, BORDA_TOT
            elif col == destaque:
                c.fill = FILL_DEST
            if isinstance(v, (int, float)):
                c.number_format = fmt(col)
    for j, col in enumerate(df.columns, 1):
        w = (larg or {}).get(col) or max(10, min(45, max(len(str(x)) for x in df[col].tolist() + [""]) + 2))
        ws.column_dimensions[get_column_letter(j)].width = max(ws.column_dimensions[get_column_letter(j)].width or 0, w)
    return lin + len(df) + 2


def aba(wb, nome, titulo, df, n_tot=0, larg=None, destaque=None, filtro=False, congelar=None):
    ws = wb.create_sheet(nome)
    ws["A1"], ws["A1"].font = titulo, F_TIT
    ws["A2"], ws["A2"].font = NOTA, F_NOTA
    escrever(ws, df, 4, n_tot, larg, destaque)
    if filtro:
        ws.auto_filter.ref = f"A4:{get_column_letter(df.shape[1])}{4 + len(df) - n_tot}"
    if congelar:
        ws.freeze_panes = congelar
    return ws


LARG_LOJA = {"Loja": 24, **{c: 13 for c in colecoes}, COL_DESTAQUE: 14, "Referências": 12,
             f"Peças da coleção atual ({COLECAO})": 16, "Estoque total (peças)": 12, "% do estoque da loja": 11}

wb = Workbook()
wb.remove(wb.active)
aba(wb, "Por loja", "Peças de coleções anteriores por loja", por_loja, 2, LARG_LOJA, COL_DESTAQUE, congelar="B5")
aba(wb, "Loja x coleção", "Peças por loja e coleção anterior (formato lista, para filtrar)", loja_col, 0,
    {"Loja": 20, "Coleção": 32, "Peças": 10}, filtro=True, congelar="A5")
aba(wb, "Loja x categoria", "Peças de coleções anteriores por loja e categoria", loja_cat, 1,
    {"Loja": 20}, "Total", congelar="B5")
d = pd.concat([detalhe, pd.DataFrame([{"Loja": "Total", "Peças": detalhe["Peças"].sum(),
                                        "SKUs (cor × tamanho)": detalhe["SKUs (cor × tamanho)"].sum()}])],
              ignore_index=True)
aba(wb, "Detalhe", "Peças de coleções anteriores por loja, coleção e referência", d, 1,
    {"Loja": 18, "Coleção": 30, "Referência": 12, "Produto": 40, "Categoria": 16, "Peças": 9,
     "SKUs (cor × tamanho)": 12}, filtro=True, congelar="D5")

notas = [
    ("Posição do estoque", f"Saldo atual da última carga do pipeline (fato_estoque, {DATA_CARGA:%d/%m/%Y %H:%M})."),
    ("Coleção atual (fora)", f"{COLECAO}: maior id_colecao entre as coleções que venderam nos últimos 30 dias "
                             f"(regra do gold.py; última venda na base em {DATA_REF:%d/%m/%Y})."),
    ("Coleções anteriores", ", ".join(colecoes) + "."),
    ("Coleções mais novas", ("Fora do relatório (não são anteriores): " +
                             ", ".join(f"{r.colecao} ({r.p} peças)" for r in futuras.itertuples()) + ".")
                            if len(futuras) else "Nenhuma coleção mais nova que a atual com estoque."),
    ("Peças", "Soma dos SKUs (cor × tamanho) com saldo positivo. Cores e tamanhos somados por referência."),
    ("Estoque total", "Todas as coleções, SKUs com saldo positivo. % do estoque da loja = anteriores ÷ total."),
    ("Referências", "Referências distintas com peça de coleção anterior. Nos totais, distintas na rede "
                    "(não é a soma das lojas)."),
    ("Saldos negativos", f"{neg_skus} SKU × loja de coleções anteriores com saldo negativo ({neg_pecas} peças), "
                         "fora da soma. São vendas sem estoque no sistema; ver validacao_saldo_estoque.xlsx."),
    ("Sem cadastro", f"{sem_cad[0]} SKU × loja com saldo e sem cadastro de produto ({sem_cad[1]} peças), fora do relatório."),
    ("Detalhe com preços", "Para preço original, preço atual, desconto e valor do estoque por referência, rodar "
                           "adhoc/2026-11-17_estoque_colecoes_anteriores.py."),
]
if n_sem_col:
    notas.append(("Atenção", f"{n_sem_col} SKU × loja com cadastro mas sem coleção: contados como anteriores."))
ws = wb.create_sheet("Notas")
ws["A1"], ws["A1"].font = "Notas e regras", F_TIT
escrever(ws, pd.DataFrame(notas, columns=["Item", "Descrição"]), 3, larg={"Item": 24, "Descrição": 110})
for (c,) in ws.iter_rows(min_row=4, min_col=2, max_col=2):
    c.alignment = Alignment(wrap_text=True, vertical="top")

xlsx = SAIDA / f"{NOME}.xlsx"
wb.save(xlsx)
print(f"Excel: {xlsx}")

# ---------- PDF (layout dos PDFs do pipeline: nota na linha 1, legenda na 2, cabeçalho na 3) ----------
if not args.sem_pdf:
    def folha(wb, nome, df, nota, legenda, n_tot, colunas, titulo, destaque=None, retrato=False):
        ws = wb.create_sheet(nome)
        ws["A1"], ws["A2"] = nota, legenda
        for j, col in enumerate(df.columns, 1):
            c = ws.cell(3, j, col)
            c.font, c.fill = Font(name=FONTE, bold=True, color="FFFFFF"), FILL_CAB
        for i, row in enumerate(df.itertuples(index=False), 4):
            tot = i > 3 + len(df) - n_tot
            for j, (col, v) in enumerate(zip(df.columns, row), 1):
                v = None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)
                c = ws.cell(i, j, v)
                if isinstance(v, (int, float)):
                    c.number_format = fmt(col)
                if tot:
                    c.font, c.fill = Font(name=FONTE, bold=True), FILL_TOT
                elif col == destaque:
                    c.font, c.fill = Font(name=FONTE, bold=True), FILL_DEST
        avisos = []
        aplicar_layout(ws, {**PADRAO_RELATORIO, "colunas": colunas, "titulo": titulo}, AGORA, avisos)
        ws["A1"].value = str(ws["A1"].value).replace("_", ".")
        ws.row_dimensions[3].height = 58           # cabeçalhos longos (nome de coleção) em até 4 linhas
        if retrato:
            ws.page_setup.orientation = "portrait"
        for a in avisos:
            print(f"  aviso PDF: {a}")

    def milhar(v):
        return f"{int(v):,}".replace(",", "_")   # "_" vira "." depois da troca de decimal

    pdf_wb = Workbook()
    pdf_wb.remove(pdf_wb.active)
    t = total
    folha(pdf_wb, "Por loja", por_loja,
          f"{milhar(t[COL_DESTAQUE])} peças de coleções anteriores na rede "
          f"({t['% do estoque da loja']:.1%} do estoque) · {milhar(sem_matriz[COL_DESTAQUE])} nas lojas, "
          f"sem a Matriz ({sem_matriz['% do estoque da loja']:.1%}) · coleção atual: {COLECAO}".replace("%", " %")
          .replace(".", ",").replace(" %", "%"),
          f"Estoque da carga de {DATA_CARGA:%d/%m/%Y %H:%M}. Peças = SKUs com saldo positivo. "
          f"Referências nos totais = distintas na rede. {neg_skus} SKUs negativos ({neg_pecas} peças) fora da soma.",
          2, {"Loja": 22, **{c: {"largura": 13, "alinhamento": "direita"} for c in colecoes},
              COL_DESTAQUE: {"largura": 13, "alinhamento": "direita"},
              "Referências": {"largura": 11, "alinhamento": "direita"},
              f"Peças da coleção atual ({COLECAO})": {"largura": 15, "alinhamento": "direita"},
              "Estoque total (peças)": {"largura": 11, "alinhamento": "direita"},
              "% do estoque da loja": {"largura": 10, "alinhamento": "direita"}},
          "Karamello · Peças de coleções anteriores por loja", COL_DESTAQUE)
    folha(pdf_wb, "Loja x categoria", loja_cat,
          "Peças de coleções anteriores por loja e categoria",
          f"Coleções: {', '.join(colecoes)}.", 1,
          {"Loja": 20, **{c: {"largura": 11, "alinhamento": "direita"} for c in loja_cat.columns if c != "Loja"}},
          "Karamello · Coleções anteriores por categoria", "Total")
    folha(pdf_wb, "Detalhe", d,
          f"Peças de coleções anteriores por loja, coleção e referência · {len(detalhe)} linhas",
          "Ordenado por loja, coleção (mais recente primeiro) e peças.", 1,
          {"Loja": 15, "Coleção": 32, "Referência": {"largura": 11, "alinhamento": "centro"}, "Produto": 34,
           "Categoria": 18, "Peças": {"largura": 8, "alinhamento": "direita"},
           "SKUs (cor × tamanho)": {"largura": 12, "alinhamento": "direita"}},
          "Karamello · Coleções anteriores · detalhe por referência", retrato=True)
    with tempfile.TemporaryDirectory(prefix="karamello_pdf_") as tmp:
        tmp_x = Path(tmp) / f"{NOME}.xlsx"
        pdf_wb.save(tmp_x)
        pdf = converter_pdf(localizar_soffice(), tmp_x, Path(tmp))
        publicar(pdf, SAIDA / f"{NOME}.pdf")
    print(f"PDF:   {SAIDA / f'{NOME}.pdf'}")

print()
print(por_loja[["Loja", COL_DESTAQUE, "Estoque total (peças)", "% do estoque da loja"]].to_string(index=False))
