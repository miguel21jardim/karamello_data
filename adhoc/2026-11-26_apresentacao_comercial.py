"""Dados da apresentação comercial da coleção atual (rede toda, julho a novembro de 2026).

Pedido (26/11/2026): montar a base de uma apresentação em PowerPoint. Um bloco por slide:
    1. Status comercial: top 20 produtos mais vendidos
    2. Visão geral: categorias mês a mês
    3. Participação percentual da coleção na venda mensal
    4. Resultado discussão produtos  -> em aberto (aguardando definição), não gerado
    5. Cores e tamanhos mais vendidos
    6. Comparativo julho a novembro: variação %, ticket médio, PA e valor médio

Escopo combinado:
- Coleção atual (regra do gold.py: maior id_colecao entre as que venderam nos últimos 30 dias).
  O bloco 3 compara a coleção com as demais, então usa todas.
- Rede toda (7 lojas, Matriz incluída). Período: desde a primeira venda da base (01/07/2026) até o
  último dia com venda. O mês corrente é parcial.
- Medida principal: peças vendidas líquidas (venda − devolução). Faturamento líquido vem junto.
- Produto = referência (cores e tamanhos somados).
- Atendimento = documento com pelo menos uma venda (devolução sozinha não conta).
  Ticket médio = faturamento ÷ atendimentos · PA = peças ÷ atendimentos · valor médio = faturamento ÷ peças.
  No bloco 6, "coleção" conta só os itens da coleção e os atendimentos que tiveram ao menos um deles.
- Estoque atual = foto de hoje (fato_estoque), saldo negativo conta como zero.
  Sell-through = peças vendidas ÷ (peças vendidas + estoque atual).
  Cobertura (dias) = estoque atual ÷ venda média diária dos últimos 30 dias (como no gold.py).

Saída em adhoc/saidas/2026-11-26_apresentacao_comercial/:
    dados_apresentacao.xlsx  (uma aba por slide + Notas)
    <bloco>.json             (mesmos dados, para gerar os gráficos/slides)

Uso:
    python adhoc/2026-11-26_apresentacao_comercial.py                  # data/ na raiz do repositório
    python adhoc/2026-11-26_apresentacao_comercial.py --dados C:/.../data
"""
import argparse
import datetime as dt
import json
from pathlib import Path

import duckdb
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ADHOC = Path(__file__).resolve().parent
RAIZ = ADHOC.parent

ap = argparse.ArgumentParser()
ap.add_argument("--dados", default=str(RAIZ / "data"), help="pasta data/ do pipeline")
ap.add_argument("--saida", default=str(ADHOC / "saidas" / "2026-11-26_apresentacao_comercial"))
ap.add_argument("--colecao", help="força a coleção (texto igual ao desc_colecao)")
ap.add_argument("--top", type=int, default=20, help="tamanho do ranking de produtos")
args = ap.parse_args()

DADOS = Path(args.dados)
CUR, RAW = DADOS / "curated", DADOS / "raw"
SAIDA = Path(args.saida)
SAIDA.mkdir(parents=True, exist_ok=True)
MESES = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]

con = duckdb.connect()
for t in ["fato_vendas", "fato_estoque", "dim_produto"]:
    con.sql(f"create view {t} as select * from read_parquet('{(CUR / t).as_posix()}.parquet')")
con.sql(f"create view cores as select * from read_csv('{(RAIZ / 'ref' / 'cores.csv').as_posix()}', header = true)")
con.sql(f"""
create view prod_extra as
select try_cast(cod_produto as bigint) as cod_produto, try_cast(id_colecao as integer) as id_colecao
from read_parquet('{(RAW / 'LinxProdutos').as_posix()}/**/*.parquet', union_by_name = true)
qualify row_number() over (partition by cod_produto
                           order by try_cast("timestamp" as bigint) desc, _extraido_em desc) = 1
""")

DATA_INI, DATA_REF = con.execute("select min(data), max(data) from fato_vendas").fetchall()[0]
if args.colecao:
    COLECAO = args.colecao.strip()
else:
    COLECAO = con.execute(f"""
    select p.colecao from fato_vendas f
    join dim_produto p using (cod_produto) join prod_extra x using (cod_produto)
    where f.data >= DATE '{DATA_REF - dt.timedelta(days=29)}' and p.colecao is not null
    order by x.id_colecao desc nulls last limit 1""").fetchall()[0][0]
print(f"Coleção: {COLECAO} · vendas de {DATA_INI:%d/%m/%Y} a {DATA_REF:%d/%m/%Y}")


def rotulo_mes(d):
    return f"{MESES[d.month - 1]}/{d:%y}"


# ---------- base de vendas com atributos do produto ----------
con.execute("""
create temp table v as
select f.data, date_trunc('month', f.data)::date as mes, f.documento_id, f.tipo_movimento,
       f.quantidade, f.valor_liquido, f.cod_produto,
       coalesce(p.referencia, 'SKU ' || f.cod_produto)  as referencia,
       coalesce(p.colecao, '(sem coleção)')             as colecao,
       coalesce(p.categoria, '(sem categoria)')         as categoria,
       coalesce(p.subcategoria, '(sem subcategoria)')   as subcategoria,
       coalesce(p.cor, '(sem cor)')                     as cor,
       coalesce(c.familia, 'Sem família')               as familia_cor,
       coalesce(p.tamanho, '(sem tamanho)')             as tamanho,
       coalesce(p.grupo_tamanho, 'Outros')              as grupo_tamanho,
       coalesce(p.ordem_tamanho, 999)                   as ordem_tamanho,
       p.colecao is not distinct from $col              as da_colecao
from fato_vendas f
left join dim_produto p using (cod_produto)
left join cores c on strip_accents(upper(trim(c.cor))) = strip_accents(upper(trim(p.cor)))
""", {"col": COLECAO})


def nome_base(nomes):
    """Prefixo comum aos nomes dos SKUs (mesma regra do gold.py), sem cor/tamanho no fim."""
    nomes = [" ".join(str(n).split()) for n in nomes if n]
    if not nomes:
        return None
    pref = nomes[0]
    for n in nomes[1:]:
        while not n.startswith(pref):
            pref = pref[:-1]
    if any(len(n) > len(pref) and n[len(pref)] != " " for n in nomes):
        pref = pref[: pref.rfind(" ")] if " " in pref else ""
    return pref.strip() or nomes[0]


skus = con.sql("""
select coalesce(referencia, 'SKU ' || cod_produto) as referencia, nome, cor, tamanho
from dim_produto where colecao is not distinct from $col""", params={"col": COLECAO}).df()


def sem_sufixo(r):
    n = " ".join(str(r["nome"] or "").split())
    # o tamanho vem padronizado (ex.: "Único"), mas no nome do cadastro ele aparece como "UN"
    tam = "UN" if r["tamanho"] == "Único" and n.upper().endswith(" UN") else r["tamanho"]
    for suf in (tam, r["cor"]):
        if suf and n.upper().endswith(" " + str(suf).upper()):
            n = n[: -len(str(suf)) - 1]
    return n


skus["nome"] = skus.apply(sem_sufixo, axis=1)
NOMES = skus.groupby("referencia")["nome"].apply(lambda s: nome_base(list(s))).to_dict()

# ---------- 1. top 20 produtos ----------
inicio_30d = DATA_REF - dt.timedelta(days=29)
top = con.execute(f"""
with venda as (
    select referencia, mode(categoria) as categoria, mode(subcategoria) as subcategoria,
           sum(quantidade) as pecas, sum(valor_liquido) as faturamento,
           sum(quantidade) filter (where data >= DATE '{inicio_30d}') as pecas_30d,
           min(data) as primeira_venda
    from v where da_colecao group by referencia
), est as (
    select coalesce(p.referencia, 'SKU ' || e.cod_produto) as referencia, sum(greatest(e.estoque, 0)) as estoque
    from fato_estoque e join dim_produto p using (cod_produto)
    where p.colecao is not distinct from $col group by 1
)
select v.*, coalesce(e.estoque, 0) as estoque
from venda v left join est e using (referencia)
""", {"col": COLECAO}).df()
total_pecas_col = top["pecas"].sum()
top = top.sort_values(["pecas", "faturamento", "referencia"], ascending=[False, False, True]).head(args.top)
top.insert(0, "rank", range(1, len(top) + 1))
top.insert(2, "produto", top["referencia"].map(NOMES))
top["pct_pecas_colecao"] = top["pecas"] / total_pecas_col
top["preco_medio"] = top["faturamento"] / top["pecas"]
top["sell_through"] = top["pecas"].clip(lower=0) / (top["pecas"].clip(lower=0) + top["estoque"])
media_dia = top["pecas_30d"].fillna(0) / 30
top["cobertura_dias"] = (top["estoque"] / media_dia).where(media_dia > 0)
top = top[["rank", "referencia", "produto", "categoria", "subcategoria", "pecas", "pct_pecas_colecao",
           "faturamento", "preco_medio", "estoque", "sell_through", "cobertura_dias", "primeira_venda"]]

# ---------- 2. categorias mês a mês ----------
cat = con.sql("""
select categoria, mes, sum(quantidade) as pecas, sum(valor_liquido) as faturamento
from v where da_colecao group by all""").df()
cat["pct_pecas_mes"] = cat["pecas"] / cat.groupby("mes")["pecas"].transform("sum")
ordem_cat = cat.groupby("categoria")["pecas"].sum().sort_values(ascending=False).index
cat_largo = (cat.pivot_table(index="categoria", columns="mes", values="pecas", aggfunc="sum", fill_value=0)
             .reindex(ordem_cat))
cat_largo.columns = [rotulo_mes(c) for c in cat_largo.columns]
cat_largo["Total"] = cat_largo.sum(axis=1)
cat_largo["% do total"] = cat_largo["Total"] / cat_largo["Total"].sum()
cat_largo = cat_largo.reset_index()
cat_pct = (cat.pivot_table(index="categoria", columns="mes", values="pct_pecas_mes", fill_value=0)
           .reindex(ordem_cat))
cat_pct.columns = [rotulo_mes(c) for c in cat_pct.columns]
cat_pct = cat_pct.reset_index()

# ---------- 3. participação da coleção na venda mensal (todas as coleções) ----------
part = con.sql("""
select colecao, da_colecao, mes, sum(quantidade) as pecas, sum(valor_liquido) as faturamento
from v group by all""").df()
part["pct_pecas_mes"] = part["pecas"] / part.groupby("mes")["pecas"].transform("sum")
part["pct_faturamento_mes"] = part["faturamento"] / part.groupby("mes")["faturamento"].transform("sum")
ordem_col = (part.groupby("colecao")["pecas"].sum().sort_values(ascending=False).index.tolist())
ordem_col = [COLECAO] + [c for c in ordem_col if c != COLECAO]
part_pct = (part.pivot_table(index="colecao", columns="mes", values="pct_pecas_mes", fill_value=0)
            .reindex(ordem_col))
part_pct.columns = [rotulo_mes(c) for c in part_pct.columns]
part_pct = part_pct.reset_index()
part_pecas = (part.pivot_table(index="colecao", columns="mes", values="pecas", aggfunc="sum", fill_value=0)
              .reindex(ordem_col))
part_pecas.columns = [rotulo_mes(c) for c in part_pecas.columns]
part_pecas["Total"] = part_pecas.sum(axis=1)
part_pecas = part_pecas.reset_index()

# ---------- 5. cores e tamanhos ----------
fam = con.sql("""
select familia_cor, sum(quantidade) as pecas, sum(valor_liquido) as faturamento
from v where da_colecao group by all order by pecas desc""").df()
fam["pct_pecas"] = fam["pecas"] / fam["pecas"].sum()
cor = con.sql("""
select cor, familia_cor, sum(quantidade) as pecas, sum(valor_liquido) as faturamento
from v where da_colecao group by all order by pecas desc""").df()
cor["pct_pecas"] = cor["pecas"] / cor["pecas"].sum()
cor.insert(0, "rank", range(1, len(cor) + 1))
tam = con.sql("""
select tamanho, grupo_tamanho, min(ordem_tamanho) as ordem, sum(quantidade) as pecas,
       sum(valor_liquido) as faturamento
from v where da_colecao group by tamanho, grupo_tamanho order by pecas desc""").df()
tam["pct_pecas"] = tam["pecas"] / tam["pecas"].sum()
tam["pct_no_grupo"] = tam["pecas"] / tam.groupby("grupo_tamanho")["pecas"].transform("sum")
tam.insert(0, "rank", range(1, len(tam) + 1))
# grade por categoria (% das peças da categoria em cada tamanho, só tamanhos com venda relevante)
tc = con.sql("""
select categoria, tamanho, min(ordem_tamanho) as ordem, sum(quantidade) as pecas
from v where da_colecao group by all""").df()
tc["pct"] = tc["pecas"] / tc.groupby("categoria")["pecas"].transform("sum")
ordem_tam = tc.groupby("tamanho")["ordem"].min().sort_values().index
tam_cat = (tc.pivot_table(index="categoria", columns="tamanho", values="pct", fill_value=0)
           .reindex(index=ordem_cat, columns=ordem_tam))
tam_cat.insert(0, "Peças", tc.groupby("categoria")["pecas"].sum().reindex(ordem_cat))
tam_cat = tam_cat.reset_index()

# ---------- 6. comparativo mensal: ticket médio, PA, valor médio ----------
def kpis(filtro):
    df = con.sql(f"""
    with doc as (
        select mes, documento_id, sum(quantidade) as pecas, sum(valor_liquido) as faturamento,
               bool_or(tipo_movimento = 'Venda') as tem_venda
        from v where {filtro} group by all
    )
    select mes, count(*) filter (where tem_venda) as atendimentos, sum(pecas) as pecas,
           sum(faturamento) as faturamento
    from doc group by mes order by mes""").df()
    tot = con.sql(f"""
    select count(distinct documento_id) filter (where tipo_movimento = 'Venda') as atendimentos,
           sum(quantidade) as pecas, sum(valor_liquido) as faturamento from v where {filtro}""").df()
    dias = con.sql(f"select mes, count(distinct data) as dias_com_venda from v where {filtro} group by mes").df()
    df = df.merge(dias, on="mes")
    tot.insert(0, "mes", None)
    tot["dias_com_venda"] = con.execute(f"select count(distinct data) from v where {filtro}").fetchall()[0][0]
    for d in (df, tot):
        d["ticket_medio"] = d["faturamento"] / d["atendimentos"]
        d["pa"] = d["pecas"] / d["atendimentos"]
        d["valor_medio"] = d["faturamento"] / d["pecas"]
        d["pecas_por_dia"] = d["pecas"] / d["dias_com_venda"]
    for c in ["pecas", "faturamento", "atendimentos", "ticket_medio", "pa", "valor_medio", "pecas_por_dia"]:
        df[f"var_{c}"] = df[c].pct_change()
    df["mes"] = df["mes"].map(rotulo_mes)
    tot["mes"] = f"Total {rotulo_mes(DATA_INI)}–{rotulo_mes(DATA_REF)}"
    return pd.concat([df, tot], ignore_index=True)


comp_col = kpis("da_colecao")
comp_rede = kpis("true")

# ---------- saída ----------
NOTA = (f"Coleção {COLECAO} · rede toda (7 lojas) · vendas de {DATA_INI:%d/%m/%Y} a {DATA_REF:%d/%m/%Y} "
        f"({rotulo_mes(DATA_REF)} parcial) · peças líquidas (venda − devolução) · gerado em {dt.date.today():%d/%m/%Y}")

ABAS = {
    "1_top20": ("Top 20 produtos da coleção (peças)", [("", top)]),
    "2_categorias": ("Categorias mês a mês (peças da coleção)",
                     [("Peças por mês", cat_largo), ("% das peças do mês", cat_pct)]),
    "3_part_colecao": ("Participação da coleção na venda mensal da rede (todas as coleções)",
                       [("% das peças do mês", part_pct), ("Peças por mês", part_pecas)]),
    "5_cores": ("Cores mais vendidas (coleção)", [("Por família de cor", fam), ("Por cor do cadastro", cor)]),
    "5_tamanhos": ("Tamanhos mais vendidos (coleção)",
                   [("Por tamanho", tam), ("% de cada tamanho na categoria", tam_cat)]),
    "6_comparativo": ("Comparativo mensal: ticket médio, PA e valor médio",
                      [("Coleção atual", comp_col), ("Rede, todas as coleções (referência)", comp_rede)]),
}

NOTAS = [
    ("Escopo", f"Coleção atual ({COLECAO}), detectada pela regra do gold.py. Rede toda, Matriz incluída. "
               "A aba 3 usa todas as coleções para mostrar o peso da coleção atual em cada mês."),
    ("Período", f"{DATA_INI:%d/%m/%Y} (início da base no Microvix) a {DATA_REF:%d/%m/%Y}. "
                f"{rotulo_mes(DATA_REF)} é parcial: compare pela média por dia ou pelos indicadores de proporção."),
    ("Peças", "Peças líquidas: vendas menos devoluções (as devoluções entram negativas)."),
    ("Atendimento", "Documento com pelo menos uma venda. Na coleção, atendimentos com ao menos um item da coleção."),
    ("Ticket médio", "Faturamento líquido ÷ atendimentos."),
    ("PA", "Peças por atendimento: peças ÷ atendimentos."),
    ("Valor médio", "Preço médio por peça: faturamento líquido ÷ peças."),
    ("Variação %", "Contra o mês anterior. No mês parcial, use a variação de peças/dia para volume."),
    ("Estoque atual", "Foto de hoje (fato_estoque), todas as lojas, saldo negativo como zero."),
    ("Sell-through", "Peças vendidas ÷ (peças vendidas + estoque atual)."),
    ("Cobertura", "Estoque atual ÷ venda média diária dos últimos 30 dias (como no gold.py)."),
    ("Cores", "Família de cor pelo de-para ref/cores.csv. 'Única ou diversas' = cor UNICA no cadastro."),
    ("Slide 4", "Resultado discussão produtos: aguardando definição, não gerado."),
]

ROXO = "4A2C5E"
F_TIT = Font(name="Arial", size=12, bold=True, color=ROXO)
F_SUB = Font(name="Arial", size=10, bold=True, color=ROXO)
F_NOTA = Font(name="Arial", size=9, italic=True, color="666666")
F_CAB = Font(name="Arial", size=10, bold=True, color="FFFFFF")
F_TXT = Font(name="Arial", size=10)
FILL_CAB = PatternFill("solid", fgColor=ROXO)


def formato(col):
    c = str(col)
    if c.startswith(("pct", "var_", "%", "sell")):
        return "0.0%"
    if c in ("faturamento", "ticket_medio", "valor_medio", "preco_medio"):
        return "R$ #,##0.00"
    if c in ("pa", "pecas_por_dia", "cobertura_dias"):
        return "0.00"
    if c == "primeira_venda":
        return "dd/mm/yyyy"
    return "#,##0"


wb = Workbook()
wb.remove(wb.active)
for aba, (titulo, blocos) in ABAS.items():
    ws = wb.create_sheet(aba)
    ws["A1"], ws["A1"].font = titulo, F_TIT
    ws["A2"], ws["A2"].font = NOTA, F_NOTA
    lin = 4
    for sub, df in blocos:
        pct_largo = sub.startswith("%")
        if sub:
            ws.cell(lin, 1, sub).font = F_SUB
            lin += 1
        for j, col in enumerate(df.columns, start=1):
            c = ws.cell(lin, j, str(col))
            c.font, c.fill = F_CAB, FILL_CAB
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[get_column_letter(j)].width = max(
                ws.column_dimensions[get_column_letter(j)].width or 0, min(max(len(str(col)) + 2, 11), 40))
        for i, row in enumerate(df.itertuples(index=False), start=lin + 1):
            for j, (col, val) in enumerate(zip(df.columns, row), start=1):
                val = None if pd.isna(val) else (val.item() if hasattr(val, "item") else val)
                c = ws.cell(i, j, val)
                c.font = F_TXT
                if j > 1 or isinstance(val, (int, float)):
                    c.number_format = "0.0%" if pct_largo and j > 1 else formato(col)
        lin += len(df) + 3
    ws.column_dimensions["A"].width = 28
    if aba == "1_top20":
        ws.column_dimensions["C"].width = 40
ws = wb.create_sheet("Notas")
ws["A1"], ws["A1"].font = "Notas e regras", F_TIT
for i, (k, d) in enumerate(NOTAS, start=3):
    ws.cell(i, 1, k).font = F_SUB
    ws.cell(i, 2, d).font = F_TXT
    ws.cell(i, 2).alignment = Alignment(wrap_text=True, vertical="top")
ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 16, 110
xlsx = SAIDA / "dados_apresentacao.xlsx"
wb.save(xlsx)


def para_json(df):
    return json.loads(df.to_json(orient="records", date_format="iso", force_ascii=False))


meta = {"colecao": COLECAO, "data_ini": str(DATA_INI), "data_ref": str(DATA_REF),
        "gerado_em": str(dt.date.today()), "nota": NOTA}
for aba, (titulo, blocos) in ABAS.items():
    conteudo = {"titulo": titulo, **meta, "blocos": {sub or "dados": para_json(df) for sub, df in blocos}}
    (SAIDA / f"{aba}.json").write_text(json.dumps(conteudo, ensure_ascii=False, indent=1), encoding="utf-8")

print(f"Excel: {xlsx}")
print(f"Peças da coleção no período: {int(total_pecas_col):,}".replace(",", "."))
