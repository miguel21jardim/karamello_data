"""Estoque das coleções que não são a atual, por loja, coleção e referência.

Pergunta (17/11/2026): ver, referência por referência, o estoque atual das coleções antigas em cada loja,
com o preço de venda e o valor do estoque (estoque × preço).

Escopo combinado:
- Fonte: fato_estoque (saldo atual da última carga) + dim_produto + dim_loja.
- Coleção atual = mesma regra do gold.py (maior id_colecao entre as que venderam nos últimos 30 dias);
  ela fica de fora. Entram todas as outras coleções e todas as lojas.
- Nível: loja × coleção × referência (sem abrir por SKU). Só SKUs com saldo positivo entram na soma.
- Valor do estoque = estoque × preço de venda atual; valor a custo = estoque × custo médio.
- Preço de venda atual = preço de tabela de hoje (fato_estoque.preco_venda); a remarcação é feita no cadastro.
- Preço de venda original (pedido de 17/11): maior preço de tabela já registrado para a referência no
  Microvix (LinxMovimento.preco_tabela_epoca das vendas e das entradas de compra, desde 30/06/2026). Os preços
  só caem com o tempo, então o maior é o primeiro. % de desconto = 1 − atual ÷ original. Limitação: remarcação
  feita antes do Microvix não aparece (o "original" é o preço de julho).
- SKUs com saldo negativo (das coleções do relatório) e SKUs com estoque mas sem cadastro de produto vão
  para a aba "Pendências", só com loja, SKU e quantidade.

Saída: adhoc/saidas/2026-11-17_estoque_colecoes_anteriores.xlsx

Uso:
    python adhoc/2026-11-17_estoque_colecoes_anteriores.py                 # data/ na raiz do repositório
    python adhoc/2026-11-17_estoque_colecoes_anteriores.py --dados C:/.../data
"""
import argparse
import datetime as dt
from pathlib import Path

import duckdb
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ADHOC = Path(__file__).resolve().parent
RAIZ = ADHOC.parent

ap = argparse.ArgumentParser()
ap.add_argument("--dados", default=str(RAIZ / "data"), help="pasta data/ do pipeline")
ap.add_argument("--saida", default=str(ADHOC / "saidas" / "2026-11-17_estoque_colecoes_anteriores.xlsx"))
ap.add_argument("--colecao", help="força a coleção atual (texto igual ao desc_colecao)")
args = ap.parse_args()

DADOS = Path(args.dados)
CUR, RAW = DADOS / "curated", DADOS / "raw"
SAIDA = Path(args.saida)
SAIDA.parent.mkdir(parents=True, exist_ok=True)

con = duckdb.connect()
for t in ["fato_vendas", "fato_estoque", "dim_produto", "dim_loja"]:
    con.sql(f"create view {t} as select * from read_parquet('{(CUR / t).as_posix()}.parquet')")
con.sql(f"""
create view prod_extra as
select try_cast(cod_produto as bigint) as cod_produto, try_cast(id_colecao as integer) as id_colecao
from read_parquet('{(RAW / 'LinxProdutos').as_posix()}/**/*.parquet', union_by_name = true)
qualify row_number() over (partition by cod_produto
                           order by try_cast("timestamp" as bigint) desc, _extraido_em desc) = 1
""")

# preço de tabela original por referência: maior preco_tabela_epoca das vendas (S com tipo '', S ou V)
# e das entradas de compra. Transferências ficam de fora (o preço delas é custo, não tabela).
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

# ---------- coleção atual (regra do gold.py) ----------
DATA_REF = con.execute("select max(data) from fato_vendas").fetchone()[0]
if args.colecao:
    COLECAO = args.colecao.strip()
else:
    COLECAO = con.execute(f"""
    select p.colecao from fato_vendas f
    join dim_produto p using (cod_produto) join prod_extra x using (cod_produto)
    where f.data >= DATE '{DATA_REF - dt.timedelta(days=29)}' and p.colecao is not null
    order by x.id_colecao desc nulls last limit 1""").fetchone()[0]
print(f"Coleção atual (fica de fora): {COLECAO} · última venda {DATA_REF:%d/%m/%Y}")

# ---------- base: SKU x loja das coleções anteriores ----------
con.execute("""
create temp table base as
select l.codigo_loja, l.loja, e.cnpj, e.cod_produto, e.estoque, e.preco_venda, e.custo_medio,
       p.referencia, p.nome, p.categoria, p.subcategoria, p.colecao, x.id_colecao,
       p.cod_produto is null as sem_cadastro
from fato_estoque e
left join dim_produto p using (cod_produto)
left join prod_extra x using (cod_produto)
left join dim_loja l using (cnpj)
where e.estoque <> 0
""")

# preço de venda por referência: confere se é único (loja, cor e tamanho); se não for, avisa
n_div = con.execute("""
select count(*) from (select referencia, cnpj from base
                      where not sem_cadastro and colecao is distinct from $c and estoque > 0
                      group by all having count(distinct preco_venda) > 1)""", {"c": COLECAO}).fetchone()[0]
if n_div:
    print(f"ATENÇÃO: {n_div} referência x loja com mais de um preço de venda; a coluna de preço mostra o maior.")

detalhe = con.execute("""
select loja                                   as "Loja",
       colecao                                as "Coleção",
       referencia                             as "Referência",
       min(nome)                              as "Produto",
       min(categoria)                         as "Categoria",
       min(subcategoria)                      as "Subcategoria",
       sum(estoque)::integer                  as "Estoque atual (peças)",
       any_value(o.preco_original)            as "Preço de venda original (R$)",
       max(preco_venda)                       as "Preço de venda atual (R$)",
       1 - max(preco_venda) / any_value(o.preco_original) as "% de desconto",
       sum(estoque * preco_venda)             as "Valor do estoque (R$)",
       sum(estoque * custo_medio)             as "Valor do estoque a custo (R$)",
       min(codigo_loja) as _ord_loja, min(id_colecao) as _ord_col
from base left join preco_original o using (referencia)
where not sem_cadastro and colecao is distinct from $c and estoque > 0
group by loja, colecao, referencia
order by _ord_loja, _ord_col, colecao, referencia
""", {"c": COLECAO}).df().drop(columns=["_ord_loja", "_ord_col"])

n_sem_orig = detalhe.loc[detalhe["Preço de venda original (R$)"].isna(), "Referência"].nunique()
if n_sem_orig:
    print(f"{n_sem_orig} referência(s) sem preço original registrado (original e desconto em branco).")

# ---------- resumo loja x coleção ----------
lojas = con.execute("select loja from dim_loja order by codigo_loja").df()["loja"].tolist()
colecoes = (con.execute("""select colecao, min(id_colecao) o from base
                           where not sem_cadastro and colecao is distinct from $c and estoque > 0
                           group by colecao order by o, colecao""", {"c": COLECAO}).df()["colecao"].tolist())


def pivo(col):
    t = detalhe.pivot_table(index="Coleção", columns="Loja", values=col, aggfunc="sum", fill_value=0)
    t = t.reindex(index=colecoes, columns=[l for l in lojas if l in t.columns], fill_value=0)
    t["Total"] = t.sum(axis=1)
    t.loc["Total"] = t.sum()
    return t.reset_index()


res_pecas = pivo("Estoque atual (peças)")
res_valor = pivo("Valor do estoque (R$)")
res_custo = pivo("Valor do estoque a custo (R$)")
res_refs = (detalhe.groupby("Coleção")["Referência"].nunique().reindex(colecoes).rename("Referências").reset_index())

# ---------- pendências: negativos das coleções do relatório + sem cadastro ----------
pend = con.execute("""
select loja as "Loja",
       case when sem_cadastro then 'Sem cadastro de produto' else 'Estoque negativo' end as "Tipo",
       cod_produto as "SKU",
       estoque::integer as "Estoque",
       codigo_loja
from base
where sem_cadastro or (colecao is distinct from $c and estoque < 0)
order by sem_cadastro, codigo_loja, cod_produto
""", {"c": COLECAO}).df().drop(columns=["codigo_loja"])

# ---------- Excel ----------
FONTE = "Arial"
F_TIT = Font(name=FONTE, size=12, bold=True, color="4A2C5E")
F_NOTA = Font(name=FONTE, size=9, italic=True, color="666666")
F_CAB = Font(name=FONTE, size=10, bold=True, color="FFFFFF")
F_TXT = Font(name=FONTE, size=10)
F_TOT = Font(name=FONTE, size=10, bold=True)
FILL_CAB = PatternFill("solid", fgColor="4A2C5E")
FILL_TOT = PatternFill("solid", fgColor="EDE7F1")
BORDA_TOT = Border(top=Side(style="thin", color="4A2C5E"))
FMT_INT, FMT_RS, FMT_PCT = "#,##0", "R$ #,##0.00", "0.0%"
NOTA = f"Posição do estoque da última carga · coleção atual ({COLECAO}) fora · gerado em {dt.date.today():%d/%m/%Y}"


def fmt_col(nome):
    if "R$" in nome:
        return FMT_RS
    if nome.startswith("%"):
        return FMT_PCT
    if nome in ("Estoque", "Referências") or "peças" in nome.lower():
        return FMT_INT
    return None


def escrever(ws, df, linha_ini, titulo=None, fmt_padrao=None, total=False, filtro=False):
    """Escreve df a partir de linha_ini (título opcional uma linha acima do cabeçalho). Devolve a próxima linha livre."""
    if titulo:
        ws.cell(row=linha_ini, column=1, value=titulo).font = F_TOT
        linha_ini += 1
    for j, col in enumerate(df.columns, start=1):
        c = ws.cell(row=linha_ini, column=j, value=col)
        c.font, c.fill = F_CAB, FILL_CAB
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, row in enumerate(df.itertuples(index=False), start=linha_ini + 1):
        ultima = total and i == linha_ini + len(df)
        for j, (col, v) in enumerate(zip(df.columns, row), start=1):
            v = None if pd.isna(v) else (v.item() if hasattr(v, "item") else v)
            c = ws.cell(row=i, column=j, value=v)
            c.font = F_TOT if ultima else F_TXT
            if ultima:
                c.fill, c.border = FILL_TOT, BORDA_TOT
            f = fmt_col(col) or (fmt_padrao if j > 1 else None)
            if f and isinstance(v, (int, float)):
                c.number_format = f
    if filtro:
        ws.auto_filter.ref = f"A{linha_ini}:{get_column_letter(len(df.columns))}{linha_ini + len(df)}"
    return linha_ini + len(df) + 2


def larguras(ws, minimo=10, maximo=50):
    for col in ws.columns:
        letra = get_column_letter(col[0].column)
        tam = max((len(f"{c.value:,.2f}") + 3 if isinstance(c.value, float) else len(str(c.value)))
                  for c in col[2:] if c.value is not None) if any(c.value is not None for c in col[2:]) else minimo
        ws.column_dimensions[letra].width = max(minimo, min(tam + 2, maximo))


with pd.ExcelWriter(SAIDA, engine="openpyxl") as xw:
    wb = xw.book

    ws = wb.create_sheet("Detalhe")
    ws["A1"], ws["A1"].font = "Estoque das coleções anteriores por loja e referência", F_TIT
    ws["A2"], ws["A2"].font = NOTA, F_NOTA
    tot = detalhe[["Estoque atual (peças)", "Valor do estoque (R$)", "Valor do estoque a custo (R$)"]].sum()
    det = pd.concat([detalhe, pd.DataFrame([{"Loja": "Total", **tot.to_dict()}])], ignore_index=True)
    escrever(ws, det, 4, total=True, filtro=False)
    ws.auto_filter.ref = f"A4:{get_column_letter(det.shape[1])}{4 + len(detalhe)}"
    ws.freeze_panes = "D5"
    larguras(ws)

    ws = wb.create_sheet("Resumo")
    ws["A1"], ws["A1"].font = "Resumo loja × coleção", F_TIT
    ws["A2"], ws["A2"].font = NOTA, F_NOTA
    r = escrever(ws, res_valor, 4, "Valor do estoque a preço de venda (R$)", FMT_RS, total=True)
    r = escrever(ws, res_custo, r, "Valor do estoque a custo (R$)", FMT_RS, total=True)
    r = escrever(ws, res_pecas, r, "Estoque atual (peças)", FMT_INT, total=True)
    escrever(ws, res_refs, r, "Referências com estoque por coleção", FMT_INT)
    larguras(ws, minimo=14)

    ws = wb.create_sheet("Pendências")
    ws["A1"], ws["A1"].font = "SKUs com estoque negativo e SKUs sem cadastro", F_TIT
    ws["A2"], ws["A2"].font = ("Negativos: só das coleções deste relatório, fora da soma do Detalhe. "
                               "Sem cadastro: SKU com estoque que não existe no cadastro de produtos (qualquer loja)."), F_NOTA
    escrever(ws, pend, 4, filtro=True)
    ws.freeze_panes = "A5"
    larguras(ws, minimo=12)

    ws = wb.create_sheet("Notas")
    notas = [
        ("Data da posição", "Estoque atual da última carga do pipeline (fato_estoque)."),
        ("Última venda na base", f"{DATA_REF:%d/%m/%Y}"),
        ("Coleção atual (excluída)", f"{COLECAO} — maior id_colecao entre as coleções que venderam nos últimos 30 dias (regra do gold.py)."),
        ("Coleções incluídas", ", ".join(colecoes)),
        ("Nível", "Loja × coleção × referência (cores e tamanhos somados)."),
        ("Estoque atual", "Soma dos SKUs com saldo positivo. SKUs com saldo negativo ficam fora da soma e aparecem na aba Pendências."),
        ("Preço de venda atual", "Preço de tabela de hoje no Microvix (fato_estoque.preco_venda); é o mesmo entre lojas, cores e "
                                 "tamanhos da referência. A remarcação é feita no cadastro, então ele já reflete o desconto."
                                 + (f" ATENÇÃO: {n_div} referência x loja com mais de um preço; mostrado o maior." if n_div else "")),
        ("Preço de venda original", "Maior preço de tabela já registrado para a referência no Microvix (vendas e entradas de compra "
                                    "desde 30/06/2026). Os preços só caem com o tempo, então é o primeiro preço. Limitação: se o "
                                    "produto já tinha sido remarcado antes do Microvix, o original é o preço de julho e o desconto "
                                    "real é maior que o mostrado."
                                    + (f" {n_sem_orig} referência(s) sem nenhum registro de preço: original e desconto em branco."
                                       if n_sem_orig else "")),
        ("% de desconto", "1 − preço de venda atual ÷ preço de venda original."),
        ("Valor do estoque", "Estoque × preço de venda atual, somado por SKU."),
        ("Valor do estoque a custo", "Estoque × custo médio da loja, somado por SKU."),
        ("Pendências", f"{(pend['Tipo'] == 'Estoque negativo').sum()} SKU x loja com estoque negativo "
                       f"({int(pend.loc[pend['Tipo'] == 'Estoque negativo', 'Estoque'].sum())} peças) e "
                       f"{(pend['Tipo'] != 'Estoque negativo').sum()} SKU x loja sem cadastro "
                       f"({int(pend.loc[pend['Tipo'] != 'Estoque negativo', 'Estoque'].sum())} peças)."),
    ]
    ws["A1"], ws["A1"].font = "Notas e regras", F_TIT
    escrever(ws, pd.DataFrame(notas, columns=["Item", "Descrição"]), 3)
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 110
    for (c,) in ws.iter_rows(min_row=4, min_col=2, max_col=2):
        c.alignment = Alignment(wrap_text=True, vertical="top")

    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

print(f"Detalhe: {len(detalhe)} linhas · {detalhe['Referência'].nunique()} referências · "
      f"{int(tot['Estoque atual (peças)'])} peças · R$ {tot['Valor do estoque (R$)']:,.2f} "
      f"(custo R$ {tot['Valor do estoque a custo (R$)']:,.2f})")
print(f"Pendências: {len(pend)} linhas")
print(f"Arquivo: {SAIDA}")
