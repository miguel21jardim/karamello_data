"""Conferência rápida da camada raw — e insumo para decidir as regras da fase 2."""
import duckdb

con = duckdb.connect()
MOV = "read_parquet('data/raw/LinxMovimento/**/*.parquet', union_by_name=true)"
PROD = "read_parquet('data/raw/LinxProdutos/**/*.parquet', union_by_name=true)"
LOJAS = "read_csv('ref/lojas.csv', all_varchar=true)"
TIPO = "coalesce(nullif(trim(tipo_transacao), ''), '(vazio)')"
OP = "trim(operacao)"  # CHAR(2): 'S' chega como 'S ' (com espaço)

print("\n== Movimento: linhas e documentos por loja e mês ==")
con.sql(f"""
    select coalesce(l.codigo_loja || ' - ' || l.nome_loja, m._cnpj_consulta) as loja,
           strftime(try_cast(m.data_documento as timestamp), '%Y-%m') as mes,
           count(*) as linhas,
           count(distinct m.transacao) as transacoes,
           count(distinct m.identificador) as documentos   -- identificador agrupa o documento
    from {MOV} m left join {LOJAS} l on l.cnpj = m._cnpj_consulta
    group by all order by all
""").show(max_rows=200)

print("\n== Movimento: combinações operacao x tipo_transacao x cancelado ==")
con.sql(f"""
    select {OP} as operacao, {TIPO} as tipo_transacao, cancelado, excluido, soma_relatorio, count(*) as linhas
    from {MOV} group by all order by linhas desc
""").show(max_rows=100)

print("\n== Saídas e devoluções válidas por natureza de operação ==")
con.sql(f"""
    select {OP} as operacao, {TIPO} as tipo_transacao, soma_relatorio, natureza_operacao,
           count(*) as linhas,
           round(sum(try_cast(quantidade as double)), 0) as qtd,
           round(sum(try_cast(valor_liquido as double)), 2) as valor_liquido
    from {MOV}
    where {OP} in ('S', 'DS') and cancelado = 'N' and excluido = 'N'
    group by all order by operacao, linhas desc
""").show(max_rows=100)

print("\n== Produtos: volume ==")
con.sql(f"""
    select count(distinct cod_produto) as skus, count(distinct referencia) as referencias
    from {PROD}
""").show()

for campo in ["desc_tamanho", "desc_setor", "desc_linha", "desc_colecao"]:
    print(f"\n== Produtos: valores de {campo} ==")
    con.sql(f"""
        select {campo}, count(distinct cod_produto) as skus
        from {PROD} group by all order by skus desc
    """).show(max_rows=60)

print("\n== Produtos: setor x linha (a linha cabe dentro do setor?) ==")
con.sql(f"""
    select desc_setor, desc_linha, count(distinct cod_produto) as skus
    from {PROD} group by all order by desc_setor, skus desc
""").show(max_rows=150)
