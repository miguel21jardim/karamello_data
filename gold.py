"""Camada gold: relatórios de gestão de estoque da coleção atual, em Excel.

Rodar depois do transform.py:
    python gold.py                      # detecta a coleção atual sozinho
    python gold.py --colecao "VERAO 26" # força uma coleção (nome igual ao desc_colecao)
    python gold.py --detalhe            # + tabela das coleções com venda e linhas por aba

Saída (sobrescreve a cada execução, nomes fixos para o Power BI ler depois), uma pasta por relatório:
    data/gold/ranking_produtos/01_ranking_produtos.xlsx
    data/gold/ranking_produtos/01_ranking_produtos_lojas.xlsx  (mesmo ranking, top 20 de cada loja)
    data/gold/cobertura/02_cobertura.xlsx
    data/gold/vendas_tamanho_linha/03_vendas_tamanho_linha.xlsx
    data/gold/ameacas_ruptura/04_ameacas_ruptura.xlsx
    data/gold/valor_medio/05_valor_medio.xlsx

Regras (requerimento validado com o cliente):
    - Escopo: só produtos da coleção atual (inclui as básicas).
    - Produto = referência (agrupa cores e tamanhos). Categoria = linha (desc_linha).
    - Vendas líquidas: devoluções já entram negativas na fato_vendas.
    - Ranking (01): mensal, só o mês corrente da data de referência (dia 1 até o último dia com
      venda; vira o mês sozinho), top 20 referências por peças vendidas (empate: faturamento,
      depois referência). Estoque atual = posição de hoje. A versão por loja aplica as mesmas
      regras a cada loja separadamente (vendas e estoque só da loja; top 20 de cada uma).
    - Cobertura (dias) = estoque atual / venda média diária dos últimos 30 dias.
      Baixa < 20 dias · Adequada 20 a 45 · Excesso > 45 (ideal ~40).
      O relatório de cobertura lista só referências com estoque atual > 0 (as sem estoque que
      ainda vendem aparecem no relatório de ameaças de ruptura).
    - Ameaça de ruptura: referência + tamanho com cobertura < 20 dias, por loja e consolidado.
    - Cobertura também traz, por referência: data de entrada no estoque (primeira entrada em
      qualquer loja, de qualquer origem), data da última venda e dias em estoque (data de
      referência do relatório - data de entrada). Entradas da implantação do Microvix ficam
      destacadas: a data é a do saldo inicial, não a chegada real do produto.
"""
import argparse
import datetime as dt
from pathlib import Path

import duckdb
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from caminhos import CURATED as CUR
from caminhos import RAW, pasta_relatorio
from log_etapa import ativar_detalhe, detalhe, titulo
from regras_cobertura import somente_com_estoque
from regras_ranking import TOP_N, periodo_mes, rotulo_mes, top_mensal, top_mensal_por_loja


JANELA_DIAS = 30        # janela da venda média
COB_BAIXA = 20          # abaixo disso: baixa cobertura / ameaça
COB_EXCESSO = 45        # acima disso: excesso

ap = argparse.ArgumentParser()
ap.add_argument("--colecao", help="força a coleção (texto igual ao desc_colecao do Microvix)")
ap.add_argument("--detalhe", action="store_true", help="mostra as coleções com venda e as linhas por aba")
args = ap.parse_args()
ativar_detalhe(args.detalhe)

con = duckdb.connect()
for t in ["fato_vendas", "fato_entradas", "fato_estoque", "dim_produto", "dim_loja"]:
    con.sql(f"create view {t} as select * from read_parquet('{(CUR / t).as_posix()}.parquet')")

# dt_inclusao e desc_linha não estão na dim_produto: pega da raw (versão mais recente).
# O id_colecao vem da dim_produto, que já aplica as correções de ref/colecoes_corrigidas.csv.
con.sql(f"""
create view prod_extra as
select try_cast(cod_produto as bigint)        as cod_produto,
       try_cast(dt_inclusao as timestamp)     as dt_inclusao,
       coalesce(nullif(trim(desc_linha), ''), '(sem linha)') as linha
from read_parquet('{RAW.as_posix()}/LinxProdutos/**/*.parquet', union_by_name = true)
qualify row_number() over (partition by cod_produto
                           order by try_cast("timestamp" as bigint) desc, _extraido_em desc) = 1
""")

# data de referência = último dia com venda (evita "zerar" a média se a extração estiver atrasada)
DATA_REF = con.sql("select max(data) from fato_vendas").fetchall()[0][0]
DATA_INI_JANELA = DATA_REF - dt.timedelta(days=JANELA_DIAS - 1)

# ---------------------------------------------------------------------
# 1. Coleção atual
# ---------------------------------------------------------------------
titulo("Coleções com venda nos últimos 30 dias")
detalhe(con.sql(f"""
select p.colecao, p.id_colecao, sum(f.quantidade) as pecas_30d,
       min(x.dt_inclusao)::date as primeira_inclusao
from fato_vendas f join dim_produto p using (cod_produto) join prod_extra x using (cod_produto)
where f.data >= DATE '{DATA_INI_JANELA}'
group by all order by p.id_colecao desc
""").df().to_string(index=False))

if args.colecao:
    COLECAO = args.colecao.strip()
else:
    # regra: maior id_colecao entre as coleções que já venderam nos últimos 30 dias
    # (ignora coleção recém-cadastrada que ainda não chegou na loja)
    COLECAO = con.sql(f"""
    select p.colecao from fato_vendas f
    join dim_produto p using (cod_produto) join prod_extra x using (cod_produto)
    where f.data >= DATE '{DATA_INI_JANELA}' and p.colecao is not null
    order by p.id_colecao desc nulls last limit 1
    """).fetchall()[0][0]
print(f"coleção: {COLECAO}" + (" (forçada)" if args.colecao else " (detectada; --colecao \"NOME\" força outra)"))

con.sql(f"""
create view sku as
select p.cod_produto, coalesce(p.referencia, '(sem referência)') as referencia, p.nome,
       p.tamanho, p.ordem_tamanho, x.linha
from dim_produto p join prod_extra x using (cod_produto)
where p.colecao = '{COLECAO.replace("'", "''")}'
""")

# Se a coleção começou há menos de 30 dias, a média usa só os dias desde a primeira venda
primeira_venda = con.sql("select min(data) from fato_vendas join sku using (cod_produto)").fetchall()[0][0]
DIAS = max(1, min(JANELA_DIAS, (DATA_REF - primeira_venda).days + 1))
INI = DATA_REF - dt.timedelta(days=DIAS - 1)
print(f"dados até {DATA_REF:%d/%m/%Y} · média diária sobre {DIAS} dias ({INI:%d/%m} a {DATA_REF:%d/%m/%Y})")


# nome "limpo" da referência: prefixo comum aos nomes dos SKUs
def nome_base(nomes):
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
NOME = skus.groupby("referencia")["nome"].apply(lambda s: nome_base(list(s))).rename("produto")
LINHA = skus.groupby("referencia")["linha"].agg(lambda s: s.mode().iat[0]).rename("linha")
ATTR = pd.concat([NOME, LINHA], axis=1).reset_index()


def classificar(cob):
    if pd.isna(cob):
        return "Sem venda"
    if cob < COB_BAIXA:
        return "Baixa"
    if cob <= COB_EXCESSO:
        return "Adequada"
    return "Excesso"


def cobertura(estoque, venda_periodo):
    media = venda_periodo / DIAS
    if estoque <= 0:
        return 0.0
    return estoque / media if media > 0 else float("nan")


# ---------------------------------------------------------------------
# Escrita do Excel (tabela simples: cabeçalho, filtro, formatos)
# ---------------------------------------------------------------------
FMT = {"R$": 'R$ #,##0.00', "qtd": '#,##0', "pct": '0.0%', "dias": '0.0', "data": 'dd/mm/yyyy'}
CAB_FONT = Font(name="Arial", bold=True, color="FFFFFF")
CAB_FILL = PatternFill("solid", fgColor="4A2C5E")
DESTAQUE_FILL = PatternFill("solid", fgColor="FFE699")
NOTA = (f"Coleção {COLECAO} · dados até {DATA_REF:%d/%m/%Y} · gerado em "
        f"{dt.datetime.now():%d/%m/%Y %H:%M}")


def salvar(relatorio, arquivo, abas, nota=NOTA):
    """abas: lista de (nome_aba, dataframe, {coluna: formato}) ou
    (nome_aba, dataframe, {coluna: formato}, {coluna: máscara booleana}, legenda) para destacar células.
    relatorio: pasta em data/gold (caminhos.RELATORIOS); nota: texto da linha 1 de cada aba (padrão: NOTA)"""
    caminho = pasta_relatorio(relatorio) / arquivo
    with pd.ExcelWriter(caminho, engine="openpyxl") as xw:
        for nome, df, *_ in abas:
            df.to_excel(xw, sheet_name=nome, index=False, startrow=2)
    wb = load_workbook(caminho)
    for nome, df, fmts, *extra in abas:
        destaques, legenda = (extra + [{}, None])[:2]
        ws = wb[nome]
        ws["A1"] = nota
        ws["A1"].font = Font(name="Arial", italic=True, color="666666")
        if legenda:
            ws["A2"] = legenda
            ws["A2"].font = Font(name="Arial", italic=True, color="666666")
            ws["A2"].fill = DESTAQUE_FILL
        for j, col in enumerate(df.columns, start=1):
            c = ws.cell(row=3, column=j)
            c.font, c.fill = CAB_FONT, CAB_FILL
            larg = max([len(str(col))] + [len(str(v)) for v in df[col].head(500)]) + 2
            ws.column_dimensions[get_column_letter(j)].width = min(max(larg, 10), 45)
            fmt = FMT.get(fmts.get(col, ""))
            for i in range(4, len(df) + 4):
                cel = ws.cell(row=i, column=j)
                cel.font = Font(name="Arial")
                if fmt:
                    cel.number_format = fmt
            if col in destaques:
                for i, marcar in enumerate(destaques[col].tolist(), start=4):
                    if marcar:
                        ws.cell(row=i, column=j).fill = DESTAQUE_FILL
        ws.freeze_panes = "B4"
        if len(df):
            ws.auto_filter.ref = f"A3:{get_column_letter(len(df.columns))}{len(df) + 3}"
    wb.save(caminho)
    GRAVADOS.append(f"{caminho.name} ({len(abas[0][1])})")
    detalhe(f"  {caminho}  ({', '.join(f'{a[0]}: {len(a[1])} linhas' for a in abas)})")


GRAVADOS = []   # "arquivo (linhas da 1ª aba)", para a linha final do log

# ---------------------------------------------------------------------
# Bases por referência (consolidado) e por referência + tamanho + loja
# ---------------------------------------------------------------------
ref = con.sql(f"""
with v as (
    select s.referencia,
           sum(f.quantidade) as pecas, sum(f.valor_liquido) as faturamento,
           sum(f.quantidade) filter (where f.data >= DATE '{INI}') as pecas_janela,
           sum(f.preco_tabela * f.quantidade) as tabela_x_qtd,
           max(f.data) filter (where f.tipo_movimento = 'Venda') as ultima_venda
    from fato_vendas f join sku s using (cod_produto) group by all
), ent as (
    select s.referencia, en.data, en.origem
    from fato_entradas en join sku s using (cod_produto)
), pe as (
    -- primeira entrada da referência em qualquer loja; marca se veio do saldo de implantação
    select ent.referencia, ent.data as data_entrada,
           bool_or(ent.origem = 'Implantação') as entrada_implantacao
    from ent join (select referencia, min(data) as data from ent group by all) m using (referencia, data)
    group by all
), e as (
    select s.referencia, sum(greatest(e.estoque, 0)) as estoque
    from fato_estoque e join sku s using (cod_produto) group by all
), r as (select distinct referencia from sku)
select r.referencia, coalesce(v.pecas, 0) as pecas, coalesce(v.faturamento, 0) as faturamento,
       coalesce(v.pecas_janela, 0) as pecas_janela, v.tabela_x_qtd, coalesce(e.estoque, 0) as estoque,
       v.ultima_venda, pe.data_entrada, coalesce(pe.entrada_implantacao, false) as entrada_implantacao
from r left join v using (referencia) left join e using (referencia) left join pe using (referencia)
""").df().merge(ATTR, on="referencia", how="left")

# ---------------------------------------------------------------------
# Relatório 1: ranking mensal (top 20 por quantidade) da coleção atual
# ---------------------------------------------------------------------
MES_INI, MES_FIM = periodo_mes(DATA_REF)
vendas_mes = con.sql(f"""
select s.referencia, sum(f.quantidade) as pecas_mes, sum(f.valor_liquido) as faturamento_mes
from fato_vendas f join sku s using (cod_produto)
where f.data between DATE '{MES_INI}' and DATE '{MES_FIM}'
group by all
""").df()
r1 = top_mensal(ref.merge(vendas_mes, on="referencia", how="inner"),
                pecas="pecas_mes", faturamento="faturamento_mes")
r1 = r1[["rank", "referencia", "produto", "linha", "pecas_mes", "faturamento_mes", "estoque"]].rename(columns={
    "rank": "Rank", "referencia": "Referência", "produto": "Produto", "linha": "Linha",
    "pecas_mes": "Peças vendidas", "faturamento_mes": "Faturamento líquido (R$)", "estoque": "Estoque atual"})
f1 = {"Peças vendidas": "qtd", "Faturamento líquido (R$)": "R$", "Estoque atual": "qtd"}
NOTA1 = (f"Coleção {COLECAO} · top {TOP_N} por peças vendidas em {rotulo_mes(MES_INI)} "
         f"({MES_INI:%d/%m} a {MES_FIM:%d/%m/%Y}) · estoque atual · gerado em "
         f"{dt.datetime.now():%d/%m/%Y %H:%M}")
salvar("ranking_produtos", "01_ranking_produtos.xlsx", [("Ranking", r1, f1)], nota=NOTA1)

# Relatório 1 por loja: as mesmas regras, aplicadas a cada loja (top 20 de cada loja no mês)
vendas_mes_loja = con.sql(f"""
with v as (
    select f.cnpj, s.referencia, sum(f.quantidade) as pecas_mes, sum(f.valor_liquido) as faturamento_mes
    from fato_vendas f join sku s using (cod_produto)
    where f.data between DATE '{MES_INI}' and DATE '{MES_FIM}'
    group by all
), e as (
    select e.cnpj, s.referencia, sum(greatest(e.estoque, 0)) as estoque_loja
    from fato_estoque e join sku s using (cod_produto) group by all
)
select l.codigo_loja, l.loja, v.referencia, v.pecas_mes, v.faturamento_mes,
       coalesce(e.estoque_loja, 0) as estoque_loja
from v join dim_loja l using (cnpj) left join e using (cnpj, referencia)
""").df().merge(ATTR, on="referencia", how="left")
r1l = top_mensal_por_loja(vendas_mes_loja, ordem_loja="codigo_loja",
                          pecas="pecas_mes", faturamento="faturamento_mes")
r1l = r1l[["loja", "rank", "referencia", "produto", "linha", "pecas_mes", "faturamento_mes",
           "estoque_loja"]].rename(columns={
    "loja": "Loja", "rank": "Rank", "referencia": "Referência", "produto": "Produto", "linha": "Linha",
    "pecas_mes": "Peças vendidas", "faturamento_mes": "Faturamento líquido (R$)",
    "estoque_loja": "Estoque atual na loja"})
NOTA1L = (f"Coleção {COLECAO} · top {TOP_N} por peças vendidas em {rotulo_mes(MES_INI)} em cada loja "
          f"({MES_INI:%d/%m} a {MES_FIM:%d/%m/%Y}) · estoque atual da loja · gerado em "
          f"{dt.datetime.now():%d/%m/%Y %H:%M}")
salvar("ranking_produtos", "01_ranking_produtos_lojas.xlsx", [
    ("Ranking por loja", r1l, {"Peças vendidas": "qtd", "Faturamento líquido (R$)": "R$",
                               "Estoque atual na loja": "qtd"})], nota=NOTA1L)

# ---------------------------------------------------------------------
# Relatório 2: cobertura x vendas (consolidado por referência)
# ---------------------------------------------------------------------
r2 = ref.copy()
r2["venda_media_dia"] = r2["pecas_janela"] / DIAS
r2["cobertura"] = [cobertura(e, v) for e, v in zip(r2["estoque"], r2["pecas_janela"])]
r2["classificacao"] = r2["cobertura"].map(classificar)
# dias em estoque contados até a mesma data de referência do restante do relatório
r2["data_entrada"] = pd.to_datetime(r2["data_entrada"])
r2["ultima_venda"] = pd.to_datetime(r2["ultima_venda"])
r2["dias_estoque"] = (pd.Timestamp(DATA_REF) - r2["data_entrada"]).dt.days.clip(lower=0)
r2 = r2.sort_values("cobertura", na_position="last").reset_index(drop=True)
# só referências com estoque atual > 0; filtra antes do destaque, do resumo e do salvar,
# para que a aba Cobertura, o autofiltro, o Resumo e o amarelo usem as mesmas linhas
r2, omitidas = somente_com_estoque(r2)
detalhe(f"  Cobertura: {omitidas} referências com estoque 0 omitidas; {len(r2)} mantidas")
implantacao = r2["entrada_implantacao"]
r2 = r2[["referencia", "produto", "linha", "estoque", "pecas_janela", "venda_media_dia",
         "cobertura", "classificacao", "data_entrada", "ultima_venda", "dias_estoque"]].rename(columns={
    "referencia": "Referência", "produto": "Produto", "linha": "Linha", "estoque": "Estoque atual",
    "pecas_janela": f"Peças vendidas ({DIAS} dias)", "venda_media_dia": "Venda média/dia",
    "cobertura": "Cobertura (dias)", "classificacao": "Classificação",
    "data_entrada": "Data de entrada no estoque", "ultima_venda": "Data da última venda",
    "dias_estoque": "Dias em estoque"})
LEGENDA_IMPL = ("Data de entrada em amarelo = saldo da implantação do Microvix (o produto já estava na "
                "loja antes; os dias em estoque são um mínimo)")
resumo2 = (r2.groupby("Classificação").agg(Referências=("Referência", "count"),
                                           Estoque=("Estoque atual", "sum"))
           .reindex(["Baixa", "Adequada", "Excesso", "Sem venda"]).fillna(0).reset_index())
assert (r2["Estoque atual"] > 0).all(), "relatório de cobertura com estoque atual <= 0"
salvar("cobertura", "02_cobertura.xlsx", [
    ("Cobertura", r2, {"Estoque atual": "qtd", f"Peças vendidas ({DIAS} dias)": "qtd",
                       "Venda média/dia": "dias", "Cobertura (dias)": "dias",
                       "Data de entrada no estoque": "data", "Data da última venda": "data",
                       "Dias em estoque": "qtd"},
     {"Data de entrada no estoque": implantacao, "Dias em estoque": implantacao}, LEGENDA_IMPL),
    ("Resumo", resumo2, {"Referências": "qtd", "Estoque": "qtd"})],
    nota=NOTA + " · somente estoque atual > 0")

# ---------------------------------------------------------------------
# Relatório 3: vendas por tamanho e linha
# ---------------------------------------------------------------------
r3 = con.sql("""
select s.linha, s.tamanho, min(s.ordem_tamanho) as ordem, sum(f.quantidade) as pecas
from fato_vendas f join sku s using (cod_produto) group by all
""").df()
r3["pct"] = r3["pecas"] / r3.groupby("linha")["pecas"].transform("sum")
ordem_tam = r3.groupby("tamanho")["ordem"].min().sort_values().index.tolist()
piv = (r3.pivot_table(index="linha", columns="tamanho", values="pct", aggfunc="sum")
       .reindex(columns=ordem_tam).fillna(0))
piv.insert(0, "Peças vendidas", r3.groupby("linha")["pecas"].sum())
piv = piv.sort_values("Peças vendidas", ascending=False).reset_index().rename(columns={"linha": "Linha"})
det = (r3.sort_values(["linha", "ordem"])[["linha", "tamanho", "pecas", "pct"]]
       .rename(columns={"linha": "Linha", "tamanho": "Tamanho", "pecas": "Peças vendidas",
                        "pct": "% na linha"}))
salvar("vendas_tamanho_linha", "03_vendas_tamanho_linha.xlsx", [
    ("Grade % por linha", piv, {"Peças vendidas": "qtd", **{t: "pct" for t in ordem_tam}}),
    ("Detalhe", det, {"Peças vendidas": "qtd", "% na linha": "pct"})])

# ---------------------------------------------------------------------
# Relatório 4: ameaças de ruptura (referência + tamanho), por loja e consolidado
# ---------------------------------------------------------------------
base4 = con.sql(f"""
with chave as (
    select distinct s.referencia, s.tamanho, s.ordem_tamanho, l.cnpj, l.loja
    from sku s cross join dim_loja l
), v as (
    select s.referencia, s.tamanho, f.cnpj, sum(f.quantidade) as pecas_janela
    from fato_vendas f join sku s using (cod_produto)
    where f.data >= DATE '{INI}' group by all
), e as (
    select s.referencia, s.tamanho, e.cnpj, sum(greatest(e.estoque, 0)) as estoque
    from fato_estoque e join sku s using (cod_produto) group by all
)
select c.referencia, c.tamanho, c.ordem_tamanho, c.cnpj, c.loja,
       coalesce(e.estoque, 0) as estoque, coalesce(v.pecas_janela, 0) as pecas_janela
from chave c left join v using (referencia, tamanho, cnpj) left join e using (referencia, tamanho, cnpj)
""").df().merge(ATTR, on="referencia", how="left")
base4["cobertura"] = [cobertura(e, v) for e, v in zip(base4["estoque"], base4["pecas_janela"])]

# lojas com sobra da mesma referência + tamanho (cobertura > 45 dias ou estoque parado sem venda)
sobra = base4[(base4["estoque"] > 0) &
              (base4["cobertura"].isna() | (base4["cobertura"] > COB_EXCESSO))]
sobra_txt = (sobra.sort_values("estoque", ascending=False)
             .assign(txt=lambda d: d["loja"] + " (" + d["estoque"].astype(int).astype(str) + " pç)")
             .groupby(["referencia", "tamanho"])["txt"].agg(", ".join).rename("lojas_com_sobra"))

# só entra como ameaça quem vendeu na janela (produto que gira) e tem cobertura < 20 dias
loja = base4[(base4["pecas_janela"] > 0) & (base4["cobertura"] < COB_BAIXA)].copy()
loja = loja.join(sobra_txt, on=["referencia", "tamanho"])
loja["lojas_com_sobra"] = loja["lojas_com_sobra"].fillna("—")
loja["venda_media_dia"] = loja["pecas_janela"] / DIAS
loja = loja.sort_values(["loja", "cobertura", "referencia", "ordem_tamanho"])
renome4 = {"loja": "Loja", "referencia": "Referência", "produto": "Produto", "linha": "Linha",
           "tamanho": "Tamanho", "estoque": "Estoque atual",
           "pecas_janela": f"Peças vendidas ({DIAS} dias)", "venda_media_dia": "Venda média/dia",
           "cobertura": "Cobertura (dias)", "lojas_com_sobra": "Lojas com sobra (transferência)"}
loja = loja[list(renome4)].rename(columns=renome4)

cons = (base4.groupby(["referencia", "tamanho", "ordem_tamanho", "produto", "linha"], dropna=False)
        [["estoque", "pecas_janela"]].sum().reset_index())
cons["cobertura"] = [cobertura(e, v) for e, v in zip(cons["estoque"], cons["pecas_janela"])]
cons = cons[(cons["pecas_janela"] > 0) & (cons["cobertura"] < COB_BAIXA)].copy()
cons["venda_media_dia"] = cons["pecas_janela"] / DIAS
cons = cons.sort_values(["cobertura", "referencia", "ordem_tamanho"])
cons = cons[[c for c in renome4 if c not in ("loja", "lojas_com_sobra")]].rename(columns=renome4)

f4 = {"Estoque atual": "qtd", f"Peças vendidas ({DIAS} dias)": "qtd",
      "Venda média/dia": "dias", "Cobertura (dias)": "dias"}
salvar("ameacas_ruptura", "04_ameacas_ruptura.xlsx", [("Por loja", loja, f4), ("Consolidado", cons, f4)])

# ---------------------------------------------------------------------
# Relatório 5: ranking por preço médio (com desconto sobre preço de tabela)
# ---------------------------------------------------------------------
r5 = ref[ref["pecas"] > 0].copy()
r5["preco_medio"] = r5["faturamento"] / r5["pecas"]
r5["preco_tabela"] = r5["tabela_x_qtd"] / r5["pecas"]
r5["desconto"] = 1 - r5["preco_medio"] / r5["preco_tabela"]
r5.loc[~(r5["preco_tabela"] > 0), ["preco_tabela", "desconto"]] = float("nan")
r5 = r5.sort_values("preco_medio", ascending=False)
r5.insert(0, "rank", range(1, len(r5) + 1))
r5 = r5[["rank", "referencia", "produto", "linha", "pecas", "faturamento", "preco_medio",
         "preco_tabela", "desconto"]].rename(columns={
    "rank": "Rank", "referencia": "Referência", "produto": "Produto", "linha": "Linha",
    "pecas": "Peças vendidas", "faturamento": "Faturamento líquido (R$)",
    "preco_medio": "Preço médio vendido (R$)", "preco_tabela": "Preço médio de tabela (R$)",
    "desconto": "Desconto médio"})
salvar("valor_medio", "05_valor_medio.xlsx", [("Ranking preço médio", r5, {
    "Peças vendidas": "qtd", "Faturamento líquido (R$)": "R$", "Preço médio vendido (R$)": "R$",
    "Preço médio de tabela (R$)": "R$", "Desconto médio": "pct"})])

print(f"gravados em data/gold: {' · '.join(GRAVADOS)}")
