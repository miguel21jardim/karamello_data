"""Referências com até 10 peças em estoque na rede, separadas por coleção, com preço original e desconto.

Pedido (23/11/2026): todas as referências, separadas por coleção, que tenham até 10 unidades em estoque
(somando a rede inteira, sem abrir por loja), com referência, nome, preço anterior (original), preço atual
e % de desconto. Entrega em Excel e em PDF.

Escopo combinado:
- Fonte: fato_estoque (saldo atual da última carga) + dim_produto.
- Todas as coleções, menos a atual (regra do gold.py: maior id_colecao entre as que venderam nos últimos
  30 dias; pedido de 23/11). Todas as lojas, inclusive a Matriz.
- Estoque da referência = soma dos SKUs com saldo positivo em todas as lojas (cores e tamanhos somados).
  Entram as referências com 1 a 10 peças.
- Preço atual = preço de tabela de hoje (fato_estoque.preco_venda); se houver mais de um, o maior.
- Preço original e % de desconto: mesma regra do 2026-11-17_estoque_colecoes_anteriores.py (maior
  preco_tabela_epoca do LinxMovimento nas vendas e entradas de compra, desde 30/06/2026).
- Correção (pedido de 23/11): com --precos, o preço original passa a ser o da aba "Preço correto" da
  planilha de correção (coluna "Preço correto (maior)", por referência), porque no Microvix muitas peças
  antigas já entraram com preço remarcado. Referência fora da planilha fica com o do Microvix.

Saídas:
    adhoc/saidas/2026-11-23_referencias_ate_10_pecas.xlsx
    adhoc/saidas/2026-11-23_referencias_ate_10_pecas.pdf

Uso:
    python adhoc/2026-11-23_referencias_ate_10_pecas.py                 # data/ na raiz do repositório
    python adhoc/2026-11-23_referencias_ate_10_pecas.py --dados C:/.../data --max 10
"""
import argparse
import datetime as dt
import sys
import subprocess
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
from pdf_relatorios import (PADRAO_RELATORIO, ErroPDF, aplicar_layout, converter_pdf,  # noqa: E402
                            localizar_soffice, publicar)

NOME = "2026-11-23_referencias_ate_10_pecas"
ap = argparse.ArgumentParser()
ap.add_argument("--dados", default=str(RAIZ / "data"), help="pasta data/ do pipeline")
ap.add_argument("--saida", default=str(ADHOC / "saidas"), help="pasta das saídas")
ap.add_argument("--max", type=int, default=10, help="estoque máximo da referência na rede")
ap.add_argument("--precos", help="planilha (.ods/.xlsx) com a aba 'Preço correto': Referência e "
                                 "'Preço correto (maior)'; substitui o preço original do Microvix")
ap.add_argument("--sem-pdf", action="store_true")
args = ap.parse_args()

DADOS = Path(args.dados)
CUR, RAW = DADOS / "curated", DADOS / "raw"
SAIDA = Path(args.saida)
SAIDA.mkdir(parents=True, exist_ok=True)
XLSX, PDF = SAIDA / f"{NOME}.xlsx", SAIDA / f"{NOME}.pdf"
MAX = args.max

con = duckdb.connect()
for t in ["fato_vendas", "fato_estoque", "dim_produto"]:
    con.sql(f"create view {t} as select * from read_parquet('{(CUR / t).as_posix()}.parquet')")
con.sql(f"""
create view prod_extra as
select try_cast(cod_produto as bigint) as cod_produto, try_cast(id_colecao as integer) as id_colecao
from read_parquet('{(RAW / 'LinxProdutos').as_posix()}/**/*.parquet', union_by_name = true)
qualify row_number() over (partition by cod_produto
                           order by try_cast("timestamp" as bigint) desc, _extraido_em desc) = 1
""")
con.sql(f"""
create view preco_original as
with mov as (
    select * from read_parquet('{(RAW / 'LinxMovimento').as_posix()}/**/*.parquet', union_by_name = true)
    qualify row_number() over (partition by _cnpj_consulta, transacao, cod_produto, ordem
                               order by try_cast("timestamp" as bigint) desc, _extraido_em desc) = 1
)
select p.referencia, max(try_cast(m.preco_tabela_epoca as double)) as preco_original
from mov m join dim_produto p on p.cod_produto = try_cast(m.cod_produto as bigint)
where trim(m.cancelado) = 'N' and trim(m.excluido) = 'N'
  and try_cast(m.preco_tabela_epoca as double) > 0
  and ((trim(m.operacao) = 'S' and coalesce(trim(m.tipo_transacao), '') in ('', 'S', 'V'))
       or (trim(m.operacao) = 'E' and m.natureza_operacao ilike '%COMPRA%'))
group by p.referencia
""")

# coleção atual (regra do gold.py): fica de fora
DATA_REF = con.execute("select max(data) from fato_vendas").fetchone()[0]
COLECAO_ATUAL = con.execute(f"""
select p.colecao from fato_vendas f
join dim_produto p using (cod_produto) join prod_extra x using (cod_produto)
where f.data >= DATE '{DATA_REF - dt.timedelta(days=29)}' and p.colecao is not null
order by x.id_colecao desc nulls last limit 1""").fetchone()[0]

ref = con.execute("""
with sku as (
    select coalesce(p.referencia, 'SKU ' || e.cod_produto) as referencia, p.nome, p.colecao, x.id_colecao, e.estoque, e.preco_venda
    from fato_estoque e join dim_produto p using (cod_produto) left join prod_extra x using (cod_produto)
    where e.estoque > 0 and p.colecao is distinct from $c
)
select coalesce(colecao, '(sem coleção)')     as "Coleção",
       referencia                             as "Referência",
       min(nome)                              as "Produto",
       sum(estoque)::integer                  as "Estoque na rede (peças)",
       any_value(o.preco_original)            as "Preço original (R$)",
       max(preco_venda)                       as "Preço atual (R$)",
       case when any_value(o.preco_original) > 0
            then greatest(1 - max(preco_venda) / any_value(o.preco_original), 0) end as "% de desconto",
       count(distinct preco_venda) > 1        as _preco_div,
       min(id_colecao)                        as _ord_col
from sku left join preco_original o using (referencia)
group by colecao, referencia
having sum(estoque) between 1 and $max
order by _ord_col nulls last, "Coleção", "Referência"
""", {"max": MAX, "c": COLECAO_ATUAL}).df()



def ler_precos(caminho):
    """Aba 'Preço correto' da planilha de correção (ODS é convertido para xlsx pelo LibreOffice)."""
    caminho = Path(caminho)
    with tempfile.TemporaryDirectory(prefix="karamello_precos_") as tmp:
        if caminho.suffix.lower() == ".ods":
            subprocess.run([str(localizar_soffice()), "--headless", "--convert-to", "xlsx", "--outdir", tmp,
                            str(caminho)], check=True, capture_output=True, timeout=120)
            caminho = Path(tmp) / f"{caminho.stem}.xlsx"
        df = pd.read_excel(caminho, sheet_name="Preço correto", dtype={"Referência": str})
    df["Referência"] = df["Referência"].str.strip()
    return df.dropna(subset=["Preço correto (maior)"]).set_index("Referência")["Preço correto (maior)"]


ref["Fonte do preço original"] = ref["Preço original (R$)"].notna().map({True: "Microvix", False: None})
n_corr = n_alt = 0
if args.precos:
    corr = ler_precos(args.precos)
    tem = ref["Referência"].isin(corr.index)
    novo = ref.loc[tem, "Referência"].map(corr)
    n_corr, n_alt = int(tem.sum()), int((novo.round(2) != ref.loc[tem, "Preço original (R$)"].round(2)).sum())
    ref.loc[tem, "Preço original (R$)"] = novo
    ref.loc[tem, "Fonte do preço original"] = "Planilha corrigida"
    orig, atual = ref["Preço original (R$)"], ref["Preço atual (R$)"]
    ref["% de desconto"] = (1 - atual / orig).clip(lower=0).where(orig > 0)
    print(f"Preços corrigidos: {n_corr} referências na planilha, {n_alt} com preço original alterado; "
          f"{len(ref) - n_corr} sem correção (fica o do Microvix): "
          f"{', '.join(ref.loc[~tem, 'Referência'])}")

n_div = int(ref["_preco_div"].sum())
ref = ref.drop(columns=["_preco_div", "_ord_col"])
colecoes = list(dict.fromkeys(ref["Coleção"]))
n_sem_orig = int(ref["Preço original (R$)"].isna().sum())

resumo = (ref.groupby("Coleção", sort=False)
          .agg(**{"Referências": ("Referência", "count"),
                  "Peças": ("Estoque na rede (peças)", "sum"),
                  "Desconto médio": ("% de desconto", "mean"),
                  "Referências com desconto": ("% de desconto", lambda s: int((s > 0.005).sum()))})
          .reset_index())
resumo.loc[len(resumo)] = ["Total", len(ref), ref["Estoque na rede (peças)"].sum(),
                           ref["% de desconto"].mean(), int((ref["% de desconto"] > 0.005).sum())]

# ---------- Excel ----------
FONTE, ROXO, LILAS = "Arial", "4A2C5E", "EDE7F1"
F_TIT = Font(name=FONTE, size=12, bold=True, color=ROXO)
F_NOTA = Font(name=FONTE, size=9, italic=True, color="666666")
F_CAB = Font(name=FONTE, size=10, bold=True, color="FFFFFF")
F_TXT = Font(name=FONTE, size=10)
F_TOT = Font(name=FONTE, size=10, bold=True)
FILL_CAB = PatternFill("solid", fgColor=ROXO)
FILL_TOT = PatternFill("solid", fgColor=LILAS)
FMT = {"Estoque na rede (peças)": "#,##0", "Referências": "#,##0", "Peças": "#,##0",
       "Referências com desconto": "#,##0", "Preço original (R$)": "R$ #,##0.00",
       "Preço atual (R$)": "R$ #,##0.00", "% de desconto": "0%", "Desconto médio": "0%"}
NOTA = (f"Referências com 1 a {MAX} peças em estoque somando todas as lojas · coleção atual ({COLECAO_ATUAL}) fora · estoque da última carga "
        f"(vendas até {DATA_REF:%d/%m/%Y}) · gerado em {dt.date.today():%d/%m/%Y}")


def escrever(ws, df, linha, total=False):
    for j, col in enumerate(df.columns, start=1):
        c = ws.cell(linha, j, col)
        c.font, c.fill = F_CAB, FILL_CAB
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, row in enumerate(df.itertuples(index=False), start=linha + 1):
        ult = total and i == linha + len(df)
        for j, (col, v) in enumerate(zip(df.columns, row), start=1):
            v = None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)
            c = ws.cell(i, j, v)
            c.font = F_TOT if ult else F_TXT
            if ult:
                c.fill, c.border = FILL_TOT, Border(top=Side(style="thin", color=ROXO))
            if col in FMT:
                c.number_format = FMT[col]


wb = Workbook()
ws = wb.active
ws.title = "Referências"
ws["A1"], ws["A1"].font = f"Referências com até {MAX} peças em estoque, por coleção", F_TIT
ws["A2"], ws["A2"].font = NOTA, F_NOTA
escrever(ws, ref, 4)
ws.auto_filter.ref = f"A4:{get_column_letter(ref.shape[1])}{4 + len(ref)}"
ws.freeze_panes = "C5"
for letra, larg in zip("ABCDEFGH", [26, 13, 42, 12, 14, 14, 12, 18]):
    ws.column_dimensions[letra].width = larg
ws.row_dimensions[4].height = 30

ws = wb.create_sheet("Resumo")
ws["A1"], ws["A1"].font = "Resumo por coleção", F_TIT
ws["A2"], ws["A2"].font = NOTA, F_NOTA
escrever(ws, resumo, 4, total=True)
for letra, larg in zip("ABCDE", [26, 13, 10, 12, 14]):
    ws.column_dimensions[letra].width = larg
ws.row_dimensions[4].height = 30

ws = wb.create_sheet("Notas")
ws["A1"], ws["A1"].font = "Notas e regras", F_TIT
notas = pd.DataFrame([
    ("Estoque na rede", f"Soma dos SKUs com saldo positivo em todas as lojas (inclusive a Matriz), cores e tamanhos "
                        f"somados. Entram as referências com 1 a {MAX} peças. SKUs com saldo negativo ficam de fora."),
    ("Coleções", f"Todas, menos a atual ({COLECAO_ATUAL}). Ordem: da mais antiga para a mais nova."),
    ("Referência", "Produto sem referência no cadastro aparece como 'SKU <código>' (um por SKU)."),
    ("Preço atual", "Preço de tabela de hoje no Microvix (fato_estoque.preco_venda). A remarcação é feita no cadastro."
                    + (f" {n_div} referência(s) têm mais de um preço entre lojas/SKUs: mostrado o maior." if n_div else "")),
    ("Preço original", "Maior preço de tabela já registrado para a referência no Microvix (vendas e entradas de "
                       "compra desde 30/06/2026). Se o produto foi remarcado antes do Microvix, o original é o preço "
                       "de julho e o desconto real é maior que o mostrado."
                       + (f" {n_sem_orig} referência(s) sem registro de preço: original e desconto em branco."
                          if n_sem_orig else "")),
    ("Correção de preços", (f"Preço original substituído pela aba 'Preço correto' da planilha "
                            f"{Path(args.precos).name} em {n_corr} referências, "
                            f"{n_alt} com valor diferente do Microvix. As demais ficam com o do Microvix "
                            f"(coluna 'Fonte do preço original').") if args.precos else "Nenhuma (só Microvix)."),
    ("% de desconto", "1 − preço atual ÷ preço original (0% quando o atual não é menor)."),
], columns=["Item", "Descrição"])
escrever(ws, notas, 3)
ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 20, 110
for (c,) in ws.iter_rows(min_row=4, min_col=2, max_col=2):
    c.alignment = Alignment(wrap_text=True, vertical="top")
wb.save(XLSX)
print(f"Excel: {XLSX}")
print(f"{len(ref)} referências · {len(colecoes)} coleções · {int(ref['Estoque na rede (peças)'].sum())} peças"
      + (f" · {n_sem_orig} sem preço original" if n_sem_orig else ""))

# ---------- PDF: A4 retrato, uma faixa por coleção ----------
if args.sem_pdf:
    sys.exit()
COLS_PDF = ["Referência", "Produto", "Estoque na rede (peças)", "Preço original (R$)", "Preço atual (R$)",
            "% de desconto"]
CFG = {**PADRAO_RELATORIO, "fonte_pt": 9, "repetir_linhas": "1:3",
       "titulo": f"Karamello · Referências com até {MAX} peças em estoque",
       "colunas": {"Referência": {"largura": 13, "alinhamento": "centro"}, "Produto": 46,
                   "Estoque na rede (peças)": {"largura": 10, "alinhamento": "centro"},
                   "Preço original (R$)": {"largura": 13, "alinhamento": "direita"},
                   "Preço atual (R$)": {"largura": 13, "alinhamento": "direita"},
                   "% de desconto": {"largura": 11, "alinhamento": "direita"}}}
SEM_VALOR = "—"

wb = Workbook()
ws = wb.active
ws.title = "Referencias"
ws["A1"] = (f"{len(ref)} referências em {len(colecoes)} coleções anteriores ({COLECAO_ATUAL} fora) · 1 a {MAX} peças na rede · "
            f"estoque da carga de {DATA_REF:%d/%m/%Y}")
ws["A2"] = (("Original = preço correto da planilha de correção (ou, sem correção, o maior registrado no Microvix). "
             if args.precos else "Original = maior preço de tabela registrado no Microvix (desde 30/06/2026). ") +
            "Desconto = 1 − atual ÷ original. Estoque = soma de todas as lojas.")
for j, col in enumerate(COLS_PDF, start=1):
    c = ws.cell(3, j, col)
    c.font, c.fill = F_CAB, FILL_CAB
i = 3
for colecao in colecoes:
    df = ref[ref["Coleção"] == colecao]
    i += 1
    ws.cell(i, 1, f"{colecao}  ({len(df)} referências · {int(df['Estoque na rede (peças)'].sum())} peças)")
    for j in range(1, len(COLS_PDF) + 1):
        ws.cell(i, j).font, ws.cell(i, j).fill = Font(bold=True, color=ROXO), FILL_TOT
    ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=len(COLS_PDF))
    for row in df[COLS_PDF].itertuples(index=False):
        i += 1
        for j, (col, v) in enumerate(zip(COLS_PDF, row), start=1):
            if pd.isna(v):
                v = SEM_VALOR if col in ("Preço original (R$)", "% de desconto") else None
            c = ws.cell(i, j, v)
            if col in FMT:
                c.number_format = FMT[col]

with tempfile.TemporaryDirectory(prefix="karamello_pdf_") as tmp:
    tmp = Path(tmp)
    x = tmp / f"{NOME}.xlsx"
    wb.save(x)
    wb = load_workbook(x)
    ws = wb.active
    avisos = []
    agora = dt.datetime.now()
    aplicar_layout(ws, CFG, agora, avisos)
    for r in range(4, ws.max_row + 1):          # faixas de coleção: alinhadas à esquerda
        if ws.cell(r, 1).fill.fgColor.rgb in (LILAS, "00" + LILAS, "FF" + LILAS):
            ws.cell(r, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.page_setup.orientation = "portrait"
    ws.page_margins.left = ws.page_margins.right = 0.4
    wb.save(x)
    for a in avisos:
        print(f"  aviso: {a}")
    try:
        publicar(converter_pdf(localizar_soffice(), x, tmp), PDF)
    except ErroPDF as e:
        sys.exit(f"ERRO no PDF: {e}")
print(f"PDF: {PDF}  ({PDF.stat().st_size / 1024:.0f} KB)")
