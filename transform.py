"""Camada curated: raw (Parquet da API) -> fato_vendas, fato_entradas, fato_estoque, dim_produto e
dim_loja para o Power BI.

Reconstrói tudo a cada execução (o volume é pequeno). Rodar depois do extract.py:
    python transform.py              # linhas gravadas e pendências de cadastro (só as que existem)
    python transform.py --detalhe    # + vendas por mês e por loja, para conferir com o Microvix
"""
import argparse

import duckdb

from caminhos import CURATED as OUT
from caminhos import RAW, REF
from log_etapa import ativar_detalhe, aviso, com_detalhe, titulo

_ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
_ap.add_argument("--detalhe", action="store_true", help="mostra as tabelas de conferência")
ativar_detalhe(_ap.parse_args().detalhe)

OUT.mkdir(parents=True, exist_ok=True)
R = RAW.as_posix()      # caminhos no SQL do DuckDB sempre com "/"
REFS = REF.as_posix()

con = duckdb.connect()

# ---------- 1. Upsert: fica a versão mais recente de cada registro (maior timestamp) ----------
con.sql(f"""
create view mov as
select * exclude (rn) from (
    select *, row_number() over (
        partition by _cnpj_consulta, transacao
        order by try_cast("timestamp" as bigint) desc, _extraido_em desc) as rn
    from read_parquet('{R}/LinxMovimento/**/*.parquet', union_by_name = true)
) where rn = 1
""")

con.sql(f"""
create view prod as
select * exclude (rn) from (
    select *, row_number() over (
        partition by cod_produto
        order by try_cast("timestamp" as bigint) desc, _extraido_em desc) as rn
    from read_parquet('{R}/LinxProdutos/**/*.parquet', union_by_name = true)
) where rn = 1
""")

con.sql(f"""
create view est as
select * exclude (rn) from (
    select *, row_number() over (
        partition by _cnpj_consulta, cod_produto
        order by try_cast("timestamp" as bigint) desc, _extraido_em desc) as rn
    from read_parquet('{R}/LinxProdutosDetalhes/**/*.parquet', union_by_name = true)
) where rn = 1
""")

# ---------- 2. De-paras ----------
con.sql(f"create view ref_lojas as select * from read_csv('{REFS}/lojas.csv', all_varchar = true)")
con.sql(f"create view ref_tamanhos as select * from read_csv('{REFS}/tamanhos.csv', all_varchar = true)")
con.sql(f"create view ref_categorias as select * from read_csv('{REFS}/categorias.csv', all_varchar = true)")
con.sql(f"create view ref_precos as select * from read_csv('{REFS}/precos_originais.csv', all_varchar = true)")
_dup = con.sql("select referencia from ref_precos group by all having count(*) > 1").fetchall()
if _dup:   # referência repetida duplicaria os SKUs na dim_produto
    raise SystemExit(f"ref/precos_originais.csv: referência repetida: {', '.join(r[0] for r in _dup)}")
# coleção corrigida à mão por referência, enquanto o cadastro do Microvix não é acertado
con.sql("create view ref_colecoes as select trim(referencia) as referencia, trim(colecao) as colecao "
        f"from read_csv('{REFS}/colecoes_corrigidas.csv', all_varchar = true)")
_dup = con.sql("select referencia from ref_colecoes group by all having count(*) > 1").fetchall()
if _dup:
    raise SystemExit(f"ref/colecoes_corrigidas.csv: referência repetida: {', '.join(r[0] for r in _dup)}")
# id de cada coleção no Microvix (a coleção de destino da correção precisa existir lá)
con.sql("""
create view colecao_ids as
select trim(desc_colecao) as colecao, max(try_cast(id_colecao as integer)) as id_colecao
from prod where nullif(trim(desc_colecao), '') is not null group by all
""")
_sem_id = con.sql("select distinct colecao from ref_colecoes anti join colecao_ids using (colecao)").fetchall()
if _sem_id:
    raise SystemExit("ref/colecoes_corrigidas.csv: coleção que não existe no cadastro do Microvix: "
                     + ", ".join(r[0] for r in _sem_id))

# ---------- 3. Fato de vendas (grão: item do documento) ----------
# Regra de venda (validada no check.py e conferida com o relatório "Vendas por Lojas" do Microvix em 07/12/2026):
#   vendas     = operacao S com tipo_transacao vazio, S ou V   (natureza "VENDA DE MERCADORIA")
#   devoluções = operacao DS                                    (entram com sinal negativo)
#   trocas     = operacao E com natureza TROCA ("[E] - TROCA NACIONAL"): a peça que volta entra com sinal
#                negativo; a peça nova sai como venda S. Assim a troca não infla a venda, como no Microvix.
#   excluídos  = transferências (T, D), ajuste de estoque (J), reserva (R), cancelados e excluídos
# Valor: valor_total do Microvix (total da linha, com desconto). O campo valor_liquido de lá é o valor de UMA
# peça: em linha com 2+ peças do mesmo produto ele subconta. A coluna continua se chamando valor_liquido aqui.
# Os campos CHAR do Microvix chegam com espaço à direita ('S '), por isso o trim().
con.sql("""
create table fato_vendas as
with base as (
    select *,
           trim(operacao) as op,
           coalesce(trim(tipo_transacao), '') as tipo,
           trim(operacao) = 'E' and natureza_operacao ilike '%TROCA%' as eh_troca,
           case when trim(operacao) in ('DS', 'E') then -1 else 1 end as sinal
    from mov
    where trim(cancelado) = 'N' and trim(excluido) = 'N' and trim(soma_relatorio) = 'S'
)
select
    _cnpj_consulta                                         as cnpj,
    try_cast(transacao as bigint)                          as transacao,
    identificador                                          as documento_id,
    cast(try_cast(data_documento as timestamp) as date)    as data,
    trim(hora_lancamento)                                  as hora,
    try_cast(cod_produto as bigint)                        as cod_produto,
    try_cast(cod_vendedor as integer)                      as cod_vendedor,
    try_cast(codigo_cliente as bigint)                     as cod_cliente,   -- 1 = CONSUMIDOR FINAL (CRM)
    case op when 'DS' then 'Devolução' when 'E' then 'Troca' else 'Venda' end as tipo_movimento,
    sinal * try_cast(quantidade as double)                 as quantidade,
    round(sinal * try_cast(valor_total as double), 2)      as valor_liquido,
    try_cast(preco_unitario as double)                     as preco_unitario,
    try_cast(preco_tabela_epoca as double)                 as preco_tabela
from base
where (op = 'S' and tipo in ('', 'S', 'V')) or op = 'DS' or eh_troca
""")

# ---------- 3b. Fato de entradas no estoque (grão: item do documento) ----------
# Toda operação E não cancelada/excluída: compra, balanço/ajuste (tipo J), transferência (T, D) e troca.
# Origem "Implantação" = primeiro "Balanço do item" de cada loja (saldo inicial ao entrar no Microvix);
# nesses casos a data não é a chegada real do produto, e sim a data em que o sistema começou.
con.sql("""
create table fato_entradas as
with base as (
    select *,
           cast(try_cast(data_documento as timestamp) as date) as dt,
           coalesce(trim(tipo_transacao), '')                  as tipo,
           trim(natureza_operacao)                             as nat,
           trim(obs)                                           as obs_t
    from mov
    where trim(cancelado) = 'N' and trim(excluido) = 'N' and trim(operacao) = 'E'
), impl as (
    select _cnpj_consulta, min(dt) as dt_impl
    from base where tipo = 'J' and obs_t = 'Balanço do item' group by all
)
select
    b._cnpj_consulta                                       as cnpj,
    try_cast(b.transacao as bigint)                        as transacao,
    b.identificador                                        as documento_id,
    b.dt                                                   as data,
    try_cast(b.cod_produto as bigint)                      as cod_produto,
    try_cast(b.quantidade as double)                       as quantidade,
    case when b.tipo = 'J' and b.obs_t = 'Balanço do item' and b.dt = i.dt_impl then 'Implantação'
         when b.tipo in ('T', 'D')                          then 'Transferência'
         when b.tipo = 'J'                                  then 'Ajuste/balanço'
         when b.nat ilike '%COMPRA%'                        then 'Compra'
         else 'Outras (troca etc.)' end                    as origem,
    b.nat                                                  as natureza_operacao,
    b.obs_t                                                as obs
from base b left join impl i using (_cnpj_consulta)
""")

# ---------- 4. Dimensões ----------
# Preço original (cheio) por referência, para calcular o desconto das coleções antigas:
#   1º ref/precos_originais.csv (preço corrigido à mão: no Microvix muitas peças antigas já entraram remarcadas);
#   2º maior preco_tabela_epoca já registrado nas vendas (S com tipo '', S ou V) e nas entradas de compra
#      (os preços só caem com o tempo, então o maior é o primeiro). Transferência fica fora: o preço é custo.
#      Limitação: o Microvix só tem movimento desde 30/06/2026.
con.sql("""
create view preco_microvix as
select trim(p.referencia) as referencia, max(try_cast(m.preco_tabela_epoca as double)) as preco
from mov m join prod p on try_cast(p.cod_produto as bigint) = try_cast(m.cod_produto as bigint)
where trim(m.cancelado) = 'N' and trim(m.excluido) = 'N'
  and try_cast(m.preco_tabela_epoca as double) > 0
  and ((trim(m.operacao) = 'S' and coalesce(trim(m.tipo_transacao), '') in ('', 'S', 'V'))
       or (trim(m.operacao) = 'E' and m.natureza_operacao ilike '%COMPRA%'))
group by all
""")

con.sql("""
create table dim_produto as
with p as (
    select *, coalesce(nullif(trim(desc_tamanho), ''), '(vazio)') as tam_orig
    from prod
)
select
    try_cast(p.cod_produto as bigint)                     as cod_produto,
    trim(p.referencia)                                    as referencia,
    trim(p.nome)                                          as nome,
    trim(p.desc_cor)                                      as cor,
    coalesce(t.tamanho, p.tam_orig)                       as tamanho,
    coalesce(t.grupo_tamanho, 'Não mapeado')              as grupo_tamanho,
    coalesce(try_cast(t.ordem as integer), 998)           as ordem_tamanho,
    coalesce(c.categoria, 'Não mapeado')                  as categoria,
    coalesce(c.subcategoria, trim(p.desc_linha))          as subcategoria,
    coalesce(rc.colecao, trim(p.desc_colecao))            as colecao,
    case when rc.referencia is not null then ci.id_colecao
         else try_cast(p.id_colecao as integer) end       as id_colecao,
    case when rc.referencia is not null then 'Corrigido' else 'Microvix' end as fonte_colecao,
    trim(p.desc_colecao)                                  as colecao_microvix,
    trim(p.desc_marca)                                    as marca,
    coalesce(c.revisar_cadastro, 'S')                     as revisar_cadastro,
    coalesce(try_cast(rp.preco_original as double), pm.preco) as preco_original,
    case when rp.referencia is not null then 'Corrigido'
         when pm.preco is not null      then 'Microvix' end as fonte_preco_original
from p
left join ref_tamanhos   t on t.tamanho_original = p.tam_orig
left join ref_categorias c on c.desc_setor = trim(p.desc_setor) and c.desc_linha = trim(p.desc_linha)
left join ref_precos    rp on trim(rp.referencia) = trim(p.referencia)
left join preco_microvix pm on pm.referencia = trim(p.referencia)
left join ref_colecoes  rc on rc.referencia = trim(p.referencia)
left join colecao_ids   ci on ci.colecao = rc.colecao
""")

con.sql("""
create table dim_loja as
select cnpj, try_cast(codigo_loja as integer) as codigo_loja, nome_loja,
       codigo_loja || ' - ' || nome_loja as loja, cnpj_formatado
from ref_lojas
""")

# Estoque atual: uma linha por produto x loja (saldo é sempre o atual, não histórico)
con.sql("""
create table fato_estoque as
select
    _cnpj_consulta                          as cnpj,
    try_cast(cod_produto as bigint)         as cod_produto,
    try_cast(quantidade as double)          as estoque,
    try_cast(preco_venda as double)         as preco_venda,
    try_cast(custo_medio as double)         as custo_medio
from est
""")

# Vendedoras (LinxVendedores, extract.py vendedores). Opcional: sem a extração, a dim_vendedor não é gravada
# e o relatório de performance mostra só o código. O código é do portal: a mesma vendedora pode vir na consulta
# de mais de uma loja; fica a versão mais recente. Sem CPF, telefone, e-mail ou endereço.
TABELAS = ["fato_vendas", "fato_entradas", "fato_estoque", "dim_produto", "dim_loja"]
if (RAW / "LinxVendedores" / "vendedores.parquet").exists():
    con.sql(f"""
    create table dim_vendedor as
    select * exclude (rn) from (
        select try_cast(cod_vendedor as integer)                                   as cod_vendedor,
               coalesce(nullif(trim(nome_vendedor), ''), nullif(trim(nome_exibicao), ''),
                        'Vendedor ' || trim(cod_vendedor))                          as nome_vendedor,
               coalesce(trim(ativo), '') = 'S'                                      as ativo,
               cast(try_cast(data_admissao as timestamp) as date)                   as data_admissao,
               cast(try_cast(data_saida as timestamp) as date)                      as data_saida,
               nullif(trim(cargo), '')                                              as cargo,
               row_number() over (partition by try_cast(cod_vendedor as integer)
                                  order by try_cast("timestamp" as bigint) desc nulls last) as rn
        from read_parquet('{R}/LinxVendedores/vendedores.parquet', union_by_name = true)
        where try_cast(cod_vendedor as integer) is not null
    ) where rn = 1
    """)
    TABELAS.append("dim_vendedor")
else:
    aviso("sem data/raw/LinxVendedores (rode: python extract.py vendedores); dim_vendedor não gravada")

linhas = {}
for tabela in TABELAS:
    con.sql(f"copy {tabela} to '{(OUT / tabela).as_posix()}.parquet' (format parquet)")
    linhas[tabela] = con.sql(f"select count(*) from {tabela}").fetchall()[0][0]
print("curated: " + " · ".join(f"{t} {n:,}" for t, n in linhas.items()))
ini_vendas, fim_vendas = con.sql("select min(data), max(data) from fato_vendas").fetchall()[0]
print(f"vendas de {ini_vendas:%d/%m/%Y} a {fim_vendas:%d/%m/%Y}")

# ---------- 5. Conferência com o relatório de vendas do Microvix (só com --detalhe) ----------
if com_detalhe():
    titulo("Vendas por mês (compare com o Microvix)")
    con.sql("""
select strftime(data, '%Y-%m') as mes,
       round(sum(valor_liquido) filter (where tipo_movimento = 'Venda'), 2)      as venda_bruta,
       round(-sum(valor_liquido) filter (where tipo_movimento = 'Devolução'), 2) as devolucoes,
       round(-sum(valor_liquido) filter (where tipo_movimento = 'Troca'), 2)     as trocas,
       round(sum(valor_liquido), 2)                                              as venda_liquida,
       sum(quantidade)                                                           as pecas_liquidas,
       count(distinct documento_id) filter (where tipo_movimento = 'Venda')      as cupons
from fato_vendas group by all order by mes
""").show()

    titulo("Vendas líquidas por loja e mês")
    con.sql("""
pivot (select l.loja, strftime(f.data, '%Y-%m') as mes, f.valor_liquido
       from fato_vendas f left join dim_loja l using (cnpj))
on mes using round(sum(valor_liquido), 2) group by loja order by loja
""").show()

# ---------- 6. Pendências de cadastro: no log só as que existem ----------
pendencias = con.sql("""
select 'venda sem produto no cadastro' as pendencia, count(*) as linhas
from fato_vendas f anti join dim_produto p using (cod_produto)
union all
select 'produto com setor/linha fora do de-para', count(*) from dim_produto where categoria = 'Não mapeado'
union all
select 'produto com tamanho fora do de-para', count(*) from dim_produto where grupo_tamanho = 'Não mapeado'
union all
select 'referência de ref/precos_originais.csv fora do cadastro', count(*)
from ref_precos r anti join dim_produto p on p.referencia = trim(r.referencia)
union all
select 'referência de ref/colecoes_corrigidas.csv fora do cadastro', count(*)
from ref_colecoes r anti join dim_produto p using (referencia)
union all
select 'correção de coleção já igual ao Microvix (pode sair do csv)', count(distinct referencia)
from dim_produto where fonte_colecao = 'Corrigido' and colecao = colecao_microvix
union all
select 'estoque negativo (produto x loja)', count(*) from fato_estoque where estoque < 0
""").fetchall()
titulo("Pendências de cadastro")
for pendencia, n in pendencias:
    if com_detalhe():
        print(f"  {pendencia}: {n}")
    elif n and not pendencia.startswith("estoque negativo"):
        aviso(f"{pendencia}: {n}")
negativos = dict(pendencias)["estoque negativo (produto x loja)"]
print(f"estoque negativo no Microvix: {negativos:,} produto x loja")
