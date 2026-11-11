"""Diagnóstico de uma referência: estoque por variação e loja, direto da camada raw.

Uso:  python conferir_referencia.py 012127
Compare com a tela de estoque do Microvix para achar onde está a diferença.
"""
import sys

import duckdb

ref = sys.argv[1]
con = duckdb.connect()
RAW = "data/raw"

print(f"\n== Variações cadastradas da referência {ref} ==")
con.sql(f"""
select cod_produto, nome, desc_cor as cor, desc_tamanho as tamanho, timestamp
from read_parquet('{RAW}/LinxProdutos/**/*.parquet', union_by_name = true)
where trim(referencia) = '{ref}'
qualify row_number() over (partition by cod_produto order by try_cast("timestamp" as bigint) desc) = 1
order by cor, tamanho
""").show(max_rows=100)

print("\n== Estoque mais recente por variação e loja (com a data em que foi extraído) ==")
con.sql(f"""
with p as (
    select distinct trim(cod_produto) as cod_produto from read_parquet('{RAW}/LinxProdutos/**/*.parquet', union_by_name = true)
    where trim(referencia) = '{ref}'
), e as (
    select *, row_number() over (partition by _cnpj_consulta, cod_produto
                                 order by try_cast("timestamp" as bigint) desc) as rn
    from read_parquet('{RAW}/LinxProdutosDetalhes/**/*.parquet', union_by_name = true)
)
select e._cnpj_consulta as cnpj, e.cod_produto, try_cast(e.quantidade as double) as estoque,
       e.timestamp, e._extraido_em
from e join p on trim(e.cod_produto) = p.cod_produto
where rn = 1
order by cnpj, cod_produto
""").show(max_rows=200)

print("\n== Total da referência por loja ==")
con.sql(f"""
with p as (
    select distinct trim(cod_produto) as cod_produto from read_parquet('{RAW}/LinxProdutos/**/*.parquet', union_by_name = true)
    where trim(referencia) = '{ref}'
), e as (
    select *, row_number() over (partition by _cnpj_consulta, cod_produto
                                 order by try_cast("timestamp" as bigint) desc) as rn
    from read_parquet('{RAW}/LinxProdutosDetalhes/**/*.parquet', union_by_name = true)
)
select coalesce(l.codigo_loja || ' - ' || l.nome_loja, e._cnpj_consulta) as loja,
       sum(try_cast(e.quantidade as double)) as estoque
from e join p on trim(e.cod_produto) = p.cod_produto
left join read_csv('ref/lojas.csv', all_varchar = true) l on l.cnpj = e._cnpj_consulta
where rn = 1
group by all order by loja
""").show()
