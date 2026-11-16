"""Faturamento por loja (mês e semana) e o que vende melhor em cada loja ao longo do tempo.

Pergunta (16/11/2026): ver o histórico de faturamento de cada loja por mês e semana, e quais categorias e
produtos funcionam melhor em cada loja ao longo do tempo.

Escopo combinado:
- Coleção atual (mesma regra do gold.py: maior id_colecao entre as que venderam nos últimos 30 dias).
  O faturamento total da loja (todas as coleções) vem junto, como referência.
- Métricas: faturamento líquido (venda − devolução), peças líquidas e sell-through.
- Sell-through do período = peças vendidas no período ÷ (peças vendidas + estoque no fim do período).
  Estoque = saldo reconstruído (fato_saldo_diario), negativos contam como zero. No mês/semana parcial,
  o "fim" é o último dia com dado.
- Produto = referência. A página ranqueia top 10 por loja e mês.
- Semana = segunda a domingo (date_trunc('week')).

Saída: JSONs em adhoc/saidas/2026-11-16_faturamento_por_loja/ (lidos pela página HTML).

Uso:
    python adhoc/2026-11-16_faturamento_por_loja.py                 # data/ na raiz do repositório
    python adhoc/2026-11-16_faturamento_por_loja.py --dados C:/.../data
"""
import argparse
import datetime as dt
import json
from pathlib import Path

import duckdb

ADHOC = Path(__file__).resolve().parent
RAIZ = ADHOC.parent

ap = argparse.ArgumentParser()
ap.add_argument("--dados", default=str(RAIZ / "data"), help="pasta data/ do pipeline")
ap.add_argument("--saida", default=str(ADHOC / "saidas" / "2026-11-16_faturamento_por_loja"))
ap.add_argument("--colecao", help="força a coleção (texto igual ao desc_colecao)")
args = ap.parse_args()

DADOS = Path(args.dados)
CUR, RAW = DADOS / "curated", DADOS / "raw"
SAIDA = Path(args.saida)
SAIDA.mkdir(parents=True, exist_ok=True)

con = duckdb.connect()
for t in ["fato_vendas", "fato_saldo_diario", "dim_produto", "dim_loja"]:
    con.sql(f"create view {t} as select * from read_parquet('{(CUR / t).as_posix()}.parquet')")
con.sql(f"""
create view prod_extra as
select try_cast(cod_produto as bigint) as cod_produto, try_cast(id_colecao as integer) as id_colecao
from read_parquet('{(RAW / 'LinxProdutos').as_posix()}/**/*.parquet', union_by_name = true)
qualify row_number() over (partition by cod_produto
                           order by try_cast("timestamp" as bigint) desc, _extraido_em desc) = 1
""")

DATA_REF = con.execute("select max(data) from fato_vendas").fetchone()[0]
if args.colecao:
    COLECAO = args.colecao.strip()
else:
    COLECAO = con.execute(f"""
    select p.colecao from fato_vendas f
    join dim_produto p using (cod_produto) join prod_extra x using (cod_produto)
    where f.data >= DATE '{DATA_REF - dt.timedelta(days=29)}' and p.colecao is not null
    order by x.id_colecao desc nulls last limit 1""").fetchone()[0]
print(f"Coleção: {COLECAO} · dados até {DATA_REF:%d/%m/%Y}")

con.execute("""
create temp table v as
select f.cnpj, f.data, date_trunc('month', f.data)::date as mes, date_trunc('week', f.data)::date as semana,
       f.documento_id, f.tipo_movimento, f.quantidade, f.valor_liquido, f.cod_produto,
       coalesce(p.referencia, '(sem referência)') as referencia, p.nome,
       coalesce(p.categoria, '(sem categoria)') as categoria, p.colecao = $col as da_colecao
from fato_vendas f left join dim_produto p using (cod_produto)
""", {"col": COLECAO})

# estoque no fim de cada mês e semana (saldo do último dia com registro até o fim do período)
con.execute("""
create temp table periodos as
select 'mes' as tipo, m as ini, least(m + interval 1 month - interval 1 day, $ref)::date as fim
from (select distinct mes as m from v)
union all
select 'semana', s, least(s + interval 6 day, $ref)::date from (select distinct semana as s from v)
""", {"ref": DATA_REF})
con.execute("""
create temp table estoque_fim as
select pr.tipo, pr.ini, s.cnpj, coalesce(p.referencia, '(sem referência)') as referencia,
       coalesce(p.categoria, '(sem categoria)') as categoria,
       greatest(arg_max(s.saldo_fechamento, s.data), 0) as estoque
from periodos pr
join fato_saldo_diario s on s.data::date <= pr.fim
join dim_produto p using (cod_produto)
where p.colecao = $col
group by pr.tipo, pr.ini, s.cnpj, s.cod_produto, p.referencia, p.categoria
""", {"col": COLECAO})


# nome da referência = palavras em comum nos nomes dos SKUs (tira cor e tamanho quando variam)
nomes = {}
for ref, nome in con.execute("select referencia, nome from dim_produto where colecao = $col and nome is not null",
                             {"col": COLECAO}).fetchall():
    nomes.setdefault(ref, []).append(nome.split())
NOME_REF = {}
for ref, lista in nomes.items():
    comum = []
    for palavras in zip(*lista):
        if len(set(palavras)) > 1:
            break
        comum.append(palavras[0])
    NOME_REF[ref] = " ".join(comum or lista[0][:-1] or lista[0])

con.execute("create temp table loja as select cnpj, codigo_loja, nome_loja from dim_loja "
            "union all select 'rede', 0, 'Rede (todas as lojas)'")


def rows(sql, params=None):
    cur = con.execute(sql, params or {})
    cols = [d[0] for d in cur.description]
    out = []
    for r in cur.fetchall():
        out.append({c: (x.isoformat() if isinstance(x, (dt.date, dt.datetime))
                        else round(x, 4) if isinstance(x, float) else x) for c, x in zip(cols, r)})
    return out


def serie(per, dias):
    # coleção: faturamento, peças, cupons (documentos com venda), ticket; total da loja como referência.
    # *_ant = mesmo valor no período anterior, para a variação.
    return rows(f"""
    with base as (
        select cnpj, {per} as periodo,
               sum(valor_liquido) filter (where da_colecao) as fat,
               sum(quantidade) filter (where da_colecao) as pecas,
               count(distinct documento_id) filter (where da_colecao and tipo_movimento = 'Venda') as cupons,
               sum(valor_liquido) as fat_total_loja
        from v group by all
        union all
        select 'rede', {per},
               sum(valor_liquido) filter (where da_colecao), sum(quantidade) filter (where da_colecao),
               count(distinct documento_id) filter (where da_colecao and tipo_movimento = 'Venda'),
               sum(valor_liquido)
        from v group by all)
    select l.codigo_loja, b.cnpj, l.nome_loja as loja, b.periodo,
           b.periodo + interval {dias} day > $ref as parcial,
           coalesce(b.fat, 0) as fat, coalesce(b.pecas, 0) as pecas, b.cupons,
           b.fat / nullif(b.cupons, 0) as ticket, b.fat_total_loja,
           lag(b.fat) over w as fat_ant, lag(b.pecas) over w as pecas_ant,
           lag(b.fat / nullif(b.cupons, 0)) over w as ticket_ant
    from base b join loja l using (cnpj)
    window w as (partition by b.cnpj order by b.periodo)
    order by l.codigo_loja, b.periodo""", {"ref": DATA_REF})


def por_dim(dim, per, tipo, dias):
    # sell-through = peças vendidas ÷ (peças vendidas + estoque no fim do período)
    return rows(f"""
    with vend as (
        select cnpj, {per} as periodo, {dim} as item, any_value(categoria) as categoria,
               sum(valor_liquido) as fat, sum(quantidade) as pecas
        from v where da_colecao group by all),
    est as (
        select cnpj, ini as periodo, {dim} as item, sum(estoque) as estoque
        from estoque_fim where tipo = '{tipo}' group by all),
    loja_x as (
        select vend.*, coalesce(est.estoque, 0) as estoque
        from vend left join est using (cnpj, periodo, item)),
    tudo as (
        select * from loja_x
        union all
        select 'rede', periodo, item, any_value(categoria), sum(fat), sum(pecas), sum(estoque)
        from loja_x group by all)
    select l.codigo_loja, t.cnpj, l.nome_loja as loja, t.periodo,
           t.periodo + interval {dias} day > $ref as parcial,
           t.item, t.categoria, t.fat, t.pecas, t.estoque,
           case when t.pecas + t.estoque > 0 then greatest(t.pecas, 0) / (t.pecas + t.estoque) end as sell_through
    from tudo t join loja l using (cnpj)
    order by l.codigo_loja, t.periodo, t.fat desc""", {"ref": DATA_REF})


CODIGO = Path(__file__).read_text(encoding="utf-8")
DESCRICAO = {
    "serie_mes": "Faturamento, peças, cupons e ticket da coleção por loja e mês",
    "serie_semana": "Faturamento, peças, cupons e ticket da coleção por loja e semana (seg-dom)",
    "cat_mes": "Faturamento, peças, estoque no fim do mês e sell-through por loja, mês e categoria",
    "cat_semana": "Faturamento, peças, estoque no fim da semana e sell-through por loja, semana e categoria",
    "ref_mes": "Faturamento, peças, estoque no fim do mês e sell-through por loja, mês e referência",
}
ref_mes = por_dim("referencia", "mes", "mes", 31)
for r in ref_mes:
    r["nome"] = NOME_REF.get(r["item"], r["item"])

saidas = {
    "serie_mes": serie("mes", 31),
    "serie_semana": serie("semana", 6),
    "cat_mes": por_dim("categoria", "mes", "mes", 31),
    "cat_semana": por_dim("categoria", "semana", "semana", 6),
    "ref_mes": ref_mes,
}
# estoque e sell-through da loja inteira no período (soma das categorias) e variação contra o período anterior
for s_chave, c_chave in [("serie_mes", "cat_mes"), ("serie_semana", "cat_semana")]:
    est = {}
    for r in saidas[c_chave]:
        est[(r["cnpj"], r["periodo"])] = est.get((r["cnpj"], r["periodo"]), 0) + r["estoque"]
    ant = {}
    for r in saidas[s_chave]:
        r["estoque"] = est.get((r["cnpj"], r["periodo"]), 0)
        tot = r["pecas"] + r["estoque"]
        r["sell_through"] = round(max(r["pecas"], 0) / tot, 4) if tot > 0 else None
        a = ant.get(r["cnpj"])
        r["st_ant"] = a["sell_through"] if a else None
        for campo in ["fat", "pecas", "ticket"]:
            r[f"var_{campo}"] = (round(r[campo] / r[f"{campo}_ant"] - 1, 4)
                                 if r.get(campo) is not None and r.get(f"{campo}_ant") else None)
        r["var_st"] = (round(r["sell_through"] - r["st_ant"], 4)
                       if r["sell_through"] is not None and r["st_ant"] is not None else None)
        ant[r["cnpj"]] = r

# o mês "parcial" usa o fim real do mês
for chave in ["serie_mes", "cat_mes", "ref_mes"]:
    for r in saidas[chave]:
        ini = dt.date.fromisoformat(r["periodo"])
        fim = (ini.replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1)
        r["parcial"] = fim > DATA_REF

for nome, dados in saidas.items():
    doc = {"rows": dados, "meta": [
        {"label": "Script", "value": CODIGO, "type": "code", "lang": "python"},
        {"label": "Coleção", "value": COLECAO},
        {"label": "Dados até", "value": f"{DATA_REF:%d/%m/%Y}"},
        {"label": "Entrada", "value": "data/curated: fato_vendas, fato_saldo_diario, dim_produto, dim_loja"},
        {"label": "Gerado em", "value": dt.datetime.now().strftime("%d/%m/%Y %H:%M")},
    ]}
    (SAIDA / f"{nome}.json").write_text(json.dumps(doc, ensure_ascii=False), encoding="utf-8")
    print(f"  {nome:<14} {len(dados):>6} linhas")

# conferência: faturamento da coleção bate com a soma direta da fato_vendas
direto = con.execute("""select sum(valor_liquido) from fato_vendas f join dim_produto p using (cod_produto)
                        where p.colecao = $col""", {"col": COLECAO}).fetchone()[0]
soma = sum(r["fat"] for r in saidas["serie_mes"] if r["cnpj"] != "rede")
rede = sum(r["fat"] for r in saidas["serie_mes"] if r["cnpj"] == "rede")
print(f"Conferência faturamento coleção: direto {direto:,.2f} · lojas {soma:,.2f} · rede {rede:,.2f}")
assert abs(direto - soma) < 1 and abs(direto - rede) < 1, "faturamento da série não bate com a fato_vendas"
