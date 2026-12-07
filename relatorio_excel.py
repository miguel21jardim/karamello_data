"""Gera o Excel para o negócio a partir da camada curated.

Rodar depois do transform.py:
    python relatorio_excel.py
Saída: data/gold/relatorio_karamello/relatorio_karamello_AAAA-MM-DD.xlsx
"""
import datetime as dt

import duckdb
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from caminhos import CURATED as CUR
from caminhos import pasta_relatorio, relativo

SAIDA = pasta_relatorio("relatorio_karamello")
HOJE = dt.date.today()
MESES = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]

# ---------- estilo ----------
FONTE = "Arial"
COR_CABECALHO = "4A2C5E"
F_TITULO = Font(name=FONTE, size=14, bold=True, color=COR_CABECALHO)
F_SUB = Font(name=FONTE, size=9, italic=True, color="666666")
F_CAB = Font(name=FONTE, size=10, bold=True, color="FFFFFF")
F_TXT = Font(name=FONTE, size=10)
F_TOTAL = Font(name=FONTE, size=10, bold=True)
FILL_CAB = PatternFill("solid", fgColor=COR_CABECALHO)
FILL_TOTAL = PatternFill("solid", fgColor="EDE7F1")
BORDA_TOTAL = Border(top=Side(style="thin", color=COR_CABECALHO))
FMT_RS = 'R$ #,##0.00;-R$ #,##0.00;"-"'
FMT_QTD = '#,##0;-#,##0;"-"'
FMT_PCT = '0.0%;-0.0%;"-"'

con = duckdb.connect()
for t in ["fato_vendas", "fato_estoque", "dim_produto", "dim_loja"]:
    con.sql(f"create view {t} as select * from read_parquet('{(CUR / t).as_posix()}.parquet')")

def nome_base(nomes):
    """Prefixo comum aos nomes dos SKUs de uma referência, cortado na última palavra inteira.
    Ex.: 'BABY LOOK BRASIL MARROM G (PC)' + 'BABY LOOK BRASIL OFF WHITE P' -> 'BABY LOOK BRASIL'."""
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


prod = con.sql("select * from dim_produto").df()
prod["referencia"] = prod["referencia"].fillna("(sem cadastro)")
NOME_REF = prod.groupby("referencia")["nome"].apply(lambda s: nome_base(list(s))).to_dict()

# grão SKU: referência + cor + tamanho (cada combinação é um cod_produto no Microvix)
con.sql("""
create view sku as
select cod_produto, coalesce(referencia, '(sem cadastro)') as referencia, cor, tamanho, ordem_tamanho,
       categoria, subcategoria, colecao
from dim_produto
""")


def rotulo_mes(ym: str) -> str:
    ano, mes = ym.split("-")
    return f"{MESES[int(mes) - 1]}/{ano[2:]}"


def titulo(ws, texto: str, subtitulo: str) -> None:
    ws["A1"] = texto
    ws["A1"].font = F_TITULO
    ws["A2"] = subtitulo
    ws["A2"].font = F_SUB
    ws.sheet_view.showGridLines = False


def escrever_tabela(ws, linha0, cabecalho, linhas, formatos, n_texto, total_linha=True, larguras=None):
    """Escreve cabeçalho + dados + linha de total (SUM). Retorna a última linha usada.
    formatos: number_format por coluna (None = texto). n_texto: colunas de texto à esquerda."""
    for j, nome in enumerate(cabecalho, start=1):
        c = ws.cell(row=linha0, column=j, value=nome)
        c.font, c.fill = F_CAB, FILL_CAB
        c.alignment = Alignment(horizontal="center" if j > n_texto else "left", vertical="center", wrap_text=True)
    ws.row_dimensions[linha0].height = 30

    for i, valores in enumerate(linhas, start=linha0 + 1):
        for j, v in enumerate(valores, start=1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = F_TXT
            if formatos[j - 1]:
                c.number_format = formatos[j - 1]
    ultima = linha0 + len(linhas)

    if total_linha and linhas:
        t = ultima + 1
        ws.cell(row=t, column=1, value="Total")
        for j in range(1, len(cabecalho) + 1):
            c = ws.cell(row=t, column=j)
            c.font, c.fill, c.border = F_TOTAL, FILL_TOTAL, BORDA_TOTAL
            if j > n_texto and formatos[j - 1] in (FMT_RS, FMT_QTD):
                col = get_column_letter(j)
                c.value = f"=SUM({col}{linha0 + 1}:{col}{ultima})"
                c.number_format = formatos[j - 1]
        ultima = t

    for j in range(1, len(cabecalho) + 1):
        ws.column_dimensions[get_column_letter(j)].width = (larguras or {}).get(j, 14)
    return ultima


def matriz(df_long, idx_cols, col_pivot, valor, ordem_colunas):
    """Pivot simples em Python: devolve (colunas, linhas) com coluna de Total via fórmula depois."""
    piv = df_long.pivot_table(index=idx_cols, columns=col_pivot, values=valor, aggfunc="sum", fill_value=0)
    piv = piv.reindex(columns=[c for c in ordem_colunas if c in piv.columns], fill_value=0)
    return piv


wb = Workbook()
atualizado = f"Dados do Linx Microvix · atualizado em {HOJE:%d/%m/%Y}"

# =====================================================================
# Aba 1: Vendas por loja e mês
# =====================================================================
ws = wb.active
ws.title = "Vendas por loja"
titulo(ws, "Vendas por loja e mês", atualizado + " · vendas líquidas de devoluções")

vend = con.sql("""
select l.codigo_loja, l.loja, strftime(f.data, '%Y-%m') as mes,
       sum(f.valor_liquido) as valor, sum(f.quantidade) as pecas
from fato_vendas f join dim_loja l using (cnpj)
group by all
""").df()
meses = sorted(vend["mes"].unique())

linha = 4
for rotulo, campo, fmt in [("Valor vendido (R$)", "valor", FMT_RS), ("Peças vendidas", "pecas", FMT_QTD)]:
    ws.cell(row=linha, column=1, value=rotulo).font = F_TOTAL
    piv = matriz(vend, ["codigo_loja", "loja"], "mes", campo, meses)
    cab = ["Loja"] + [rotulo_mes(m) for m in meses] + ["Total"]
    n = len(meses)
    linhas = []
    for k, ((_, loja), row) in enumerate(piv.iterrows()):
        r = linha + 2 + k
        total = f"=SUM(B{r}:{get_column_letter(n + 1)}{r})"
        linhas.append([loja] + [round(float(v), 2) for v in row.values] + [total])
    linha = escrever_tabela(ws, linha + 1, cab, linhas, [None] + [fmt] * (n + 1), 1,
                            larguras={1: 22}) + 3
ws.freeze_panes = "B6"

# =====================================================================
# Aba 2: Estoque atual por variação (referência + cor + tamanho) e loja
# =====================================================================
ws = wb.create_sheet("Estoque por referência")
titulo(ws, "Estoque atual por referência, cor e tamanho",
       atualizado + " · uma linha por variação (código do produto) · só variações com saldo")

est = con.sql("""
select e.cod_produto, coalesce(s.referencia, '(sem cadastro)') as referencia,
       coalesce(s.cor, '') as cor, coalesce(s.tamanho, '') as tamanho,
       coalesce(s.ordem_tamanho, 998) as ordem_tamanho, coalesce(s.categoria, '') as categoria,
       coalesce(s.subcategoria, '') as subcategoria, coalesce(s.colecao, '') as colecao,
       l.codigo_loja, l.loja, e.estoque
from fato_estoque e
join dim_loja l using (cnpj)
left join sku s using (cod_produto)
""").df()
lojas = est[["codigo_loja", "loja"]].drop_duplicates().sort_values("codigo_loja")["loja"].tolist()
idx = ["referencia", "cor", "ordem_tamanho", "tamanho", "cod_produto", "categoria", "subcategoria", "colecao"]
piv = matriz(est, idx, "loja", "estoque", lojas)
piv = piv[(piv != 0).any(axis=1)].sort_index()

cab = ["Referência", "Produto", "Cor", "Tamanho", "Código", "Categoria", "Subcategoria", "Coleção"] + lojas + ["Total"]
n0 = 8
linhas = []
for k, ((ref, cor, _, tam, cod, cat, sub, col), row) in enumerate(piv.iterrows()):
    r = 5 + k
    total = f"=SUM({get_column_letter(n0 + 1)}{r}:{get_column_letter(n0 + len(lojas))}{r})"
    linhas.append([ref, NOME_REF.get(ref), cor, tam, int(cod), cat, sub, col]
                  + [float(row[l]) for l in lojas] + [total])
fim = escrever_tabela(ws, 4, cab, linhas, [None] * n0 + [FMT_QTD] * (len(lojas) + 1), n0,
                      larguras={1: 12, 2: 30, 3: 16, 4: 9, 5: 9, 6: 16, 7: 14, 8: 22})
ws.freeze_panes = "F5"
ws.auto_filter.ref = f"A4:{get_column_letter(len(cab))}{fim - 1}"

# =====================================================================
# Aba 3: Vendas por variação (com estoque atual ao lado)
# =====================================================================
ws = wb.create_sheet("Vendas por referência")
data_ini = con.sql("select min(data) from fato_vendas").fetchall()[0][0]
titulo(ws, "Vendas acumuladas por referência, cor e tamanho",
       atualizado + f" · vendas desde {data_ini:%d/%m/%Y}, líquidas de devoluções · todas as lojas · "
                    "referências que mais venderam primeiro")

ref = con.sql("""
with v as (
    select cod_produto, sum(quantidade) as pecas, sum(valor_liquido) as valor
    from fato_vendas group by all
), e as (
    select cod_produto, sum(estoque) as estoque from fato_estoque group by all
), base as (
    select v.cod_produto, coalesce(s.referencia, '(sem cadastro)') as referencia,
           coalesce(s.cor, '') as cor, coalesce(s.tamanho, '') as tamanho,
           coalesce(s.ordem_tamanho, 998) as ordem_tamanho, s.categoria, s.subcategoria, s.colecao,
           v.pecas, v.valor, coalesce(e.estoque, 0) as estoque
    from v left join sku s using (cod_produto) left join e using (cod_produto)
)
select *, sum(valor) over (partition by referencia) as valor_ref
from base
order by valor_ref desc, referencia, cor, ordem_tamanho
""").df()

cab = ["Referência", "Produto", "Cor", "Tamanho", "Código", "Categoria", "Subcategoria", "Coleção",
       "Peças vendidas", "Valor vendido (R$)", "Preço médio (R$)", "Estoque atual (peças)", "% vendido"]
linhas = []
for k, row in enumerate(ref.itertuples(index=False)):
    r = 5 + k
    linhas.append([row.referencia, NOME_REF.get(row.referencia), row.cor, row.tamanho, int(row.cod_produto),
                   row.categoria, row.subcategoria, row.colecao,
                   float(row.pecas), round(float(row.valor), 2),
                   f"=IF(I{r}>0,J{r}/I{r},0)", float(row.estoque),
                   f"=IF(I{r}+L{r}>0,I{r}/(I{r}+L{r}),0)"])
fim = escrever_tabela(ws, 4, cab, linhas,
                      [None] * 8 + [FMT_QTD, FMT_RS, None, FMT_QTD, None], 8,
                      larguras={1: 12, 2: 30, 3: 16, 4: 9, 5: 9, 6: 16, 7: 14, 8: 22,
                                9: 11, 10: 15, 11: 13, 12: 13, 13: 10})
for r in range(5, 5 + len(linhas)):
    ws.cell(row=r, column=11).number_format = FMT_RS
    ws.cell(row=r, column=13).number_format = FMT_PCT
ws.cell(row=fim, column=11, value=f"=IF(I{fim}>0,J{fim}/I{fim},0)").number_format = FMT_RS
ws.cell(row=fim, column=13, value=f"=IF(I{fim}+L{fim}>0,I{fim}/(I{fim}+L{fim}),0)").number_format = FMT_PCT
ws.freeze_panes = "F5"
ws.auto_filter.ref = f"A4:M{fim - 1}"
ws.cell(row=fim + 2, column=1, value="% vendido = peças vendidas ÷ (peças vendidas + estoque atual). "
        "Indica quanto da variação já girou; não considera peças transferidas ou ajustadas.").font = F_SUB

arquivo = SAIDA / f"relatorio_karamello_{HOJE:%Y-%m-%d}.xlsx"
wb.save(arquivo)
print(f"Gravado: {relativo(arquivo)}")
