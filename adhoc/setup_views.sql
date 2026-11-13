-- Views do espaço ad hoc (adhoc/analise.duckdb).
--
-- Só leitura: as views apontam para os arquivos de data/curated e data/gold, então sempre
-- refletem a última execução do pipeline. Os caminhos são relativos à raiz do repositório;
-- o setup.py e o utils.conectar() apontam o file_search_path do DuckDB para a raiz.
--
-- Recriar: python adhoc/setup.py

install excel;
load excel;

-- ---------- curated (Parquet) ----------

create or replace view lojas as
select * from read_parquet('data/curated/dim_loja*.parquet', union_by_name = true);

create or replace view produtos as
select * from read_parquet('data/curated/dim_produto*.parquet', union_by_name = true);

-- saldo atual por produto x loja (não é histórico)
create or replace view estoque as
select * from read_parquet('data/curated/fato_estoque*.parquet', union_by_name = true);

create or replace view vendas as
select * from read_parquet('data/curated/fato_vendas*.parquet', union_by_name = true);

-- ---------- gold (Excel) ----------
-- Os relatórios do gold.py têm título na linha 1, linha 2 em branco e cabeçalho na linha 3.
-- Por isso cada aba é lida a partir de A3, e as linhas vazias do fim da planilha são filtradas.
-- Se o gold.py mudar o layout (colunas ou nome das abas), a view quebra no setup.py.

create or replace view gold_ranking_produtos as
select "Rank faturamento"          as rank_faturamento,
       "Rank quantidade"           as rank_quantidade,
       "Referência"                as referencia,
       "Produto"                   as produto,
       "Linha"                     as linha,
       "Peças vendidas"            as pecas_vendidas,
       "Faturamento líquido (R$)"  as faturamento_liquido,
       "Estoque atual"             as estoque_atual
from read_xlsx('data/gold/01_ranking_produtos.xlsx', sheet = 'Ranking', range = 'A3:H')
where "Referência" is not null;

create or replace view gold_menos_vendidos as
select "Rank faturamento"          as rank_faturamento,
       "Rank quantidade"           as rank_quantidade,
       "Referência"                as referencia,
       "Produto"                   as produto,
       "Linha"                     as linha,
       "Peças vendidas"            as pecas_vendidas,
       "Faturamento líquido (R$)"  as faturamento_liquido,
       "Estoque atual"             as estoque_atual
from read_xlsx('data/gold/01_ranking_produtos.xlsx', sheet = '30 menos vendidos', range = 'A3:H')
where "Referência" is not null;

create or replace view gold_cobertura as
select "Referência"                as referencia,
       "Produto"                   as produto,
       "Linha"                     as linha,
       "Estoque atual"             as estoque_atual,
       "Peças vendidas (30 dias)"  as pecas_vendidas_30d,
       "Venda média/dia"           as venda_media_dia,
       "Cobertura (dias)"          as cobertura_dias,
       "Classificação"             as classificacao,
       "Data de entrada no estoque" as data_entrada_estoque,
       "Data da última venda"      as data_ultima_venda,
       "Dias em estoque"           as dias_em_estoque
from read_xlsx('data/gold/02_cobertura.xlsx', sheet = 'Cobertura', range = 'A3:K')
where "Referência" is not null;

create or replace view gold_cobertura_resumo as
select "Classificação"             as classificacao,
       "Referências"               as referencias,
       "Estoque"                   as estoque
from read_xlsx('data/gold/02_cobertura.xlsx', sheet = 'Resumo', range = 'A3:C')
where "Classificação" is not null;

-- formato largo: uma coluna de % por tamanho
create or replace view gold_grade_linha as
select * rename ("Linha" as linha, "Peças vendidas" as pecas_vendidas)
from read_xlsx('data/gold/03_vendas_tamanho_linha.xlsx', sheet = 'Grade % por linha', range = 'A3:O')
where "Linha" is not null;

create or replace view gold_grade_detalhe as
select "Linha"                     as linha,
       "Tamanho"                   as tamanho,
       "Peças vendidas"            as pecas_vendidas,
       "% na linha"                as pct_na_linha
from read_xlsx('data/gold/03_vendas_tamanho_linha.xlsx', sheet = 'Detalhe', range = 'A3:D')
where "Linha" is not null;

create or replace view gold_ruptura_loja as
select "Loja"                            as loja,
       "Referência"                      as referencia,
       "Produto"                         as produto,
       "Linha"                           as linha,
       "Tamanho"                         as tamanho,
       "Estoque atual"                   as estoque_atual,
       "Peças vendidas (30 dias)"        as pecas_vendidas_30d,
       "Venda média/dia"                 as venda_media_dia,
       "Cobertura (dias)"                as cobertura_dias,
       "Lojas com sobra (transferência)" as lojas_com_sobra
from read_xlsx('data/gold/04_ameacas_ruptura.xlsx', sheet = 'Por loja', range = 'A3:J')
where "Loja" is not null;

create or replace view gold_ruptura_consolidado as
select "Referência"                as referencia,
       "Produto"                   as produto,
       "Linha"                     as linha,
       "Tamanho"                   as tamanho,
       "Estoque atual"             as estoque_atual,
       "Peças vendidas (30 dias)"  as pecas_vendidas_30d,
       "Venda média/dia"           as venda_media_dia,
       "Cobertura (dias)"          as cobertura_dias
from read_xlsx('data/gold/04_ameacas_ruptura.xlsx', sheet = 'Consolidado', range = 'A3:H')
where "Referência" is not null;

create or replace view gold_valor_medio as
select "Rank"                         as rank,
       "Referência"                   as referencia,
       "Produto"                      as produto,
       "Linha"                        as linha,
       "Peças vendidas"               as pecas_vendidas,
       "Faturamento líquido (R$)"     as faturamento_liquido,
       "Preço médio vendido (R$)"     as preco_medio_vendido,
       "Preço médio de tabela (R$)"   as preco_medio_tabela,
       "Desconto médio"               as desconto_medio
from read_xlsx('data/gold/05_valor_medio.xlsx', sheet = 'Ranking preço médio', range = 'A3:I')
where "Referência" is not null;
