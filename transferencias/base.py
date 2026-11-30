"""Leitura da camada curated para a proposta de transferência.

Tudo sai como DataFrame do pandas, já no formato que as regras usam. Nenhuma regra de decisão aqui.
"""
import datetime as dt
from dataclasses import dataclass
from pathlib import Path

import duckdb
import pandas as pd

from estoque.validacao import parear_transferencias

from .config import CURATED

CODIGO_MATRIZ = 1     # ref/lojas.csv: 1 - Matriz (estoque central e e-commerce)


@dataclass
class Base:
    data_ref: dt.date
    lojas: pd.DataFrame          # cnpj, codigo_loja, loja, fisica
    produtos: pd.DataFrame       # cod_produto, referencia, nome, cor, tamanho, ordem_tamanho, categoria, colecao, id_colecao
    estoque: pd.DataFrame        # cnpj, cod_produto, estoque, custo_medio, preco_venda (saldo atual do Microvix)
    vendas: pd.DataFrame         # cnpj, cod_produto, data, tipo_movimento, quantidade, valor_liquido (histórico)
    entradas: pd.DataFrame       # cnpj, cod_produto, data, origem
    transferencias: pd.DataFrame  # pareamento saída x entrada (estoque.validacao.parear_transferencias)
    fora_cadastro: pd.DataFrame  # cnpj, cod_produto, estoque (SKU com saldo e sem cadastro)


def carregar(pasta: Path = CURATED) -> Base:
    con = duckdb.connect()
    for t in ["fato_vendas", "fato_estoque", "fato_entradas", "dim_produto", "dim_loja",
              "fato_movimento_estoque"]:
        con.sql(f"create view {t} as select * from read_parquet('{(pasta / t).as_posix()}.parquet')")

    data_ref = con.sql("select max(data) from fato_vendas").fetchall()[0][0]
    lojas = con.sql("select cnpj, codigo_loja, nome_loja as loja from dim_loja order by codigo_loja").df()
    lojas["codigo_loja"] = pd.to_numeric(lojas["codigo_loja"])
    lojas["fisica"] = lojas["codigo_loja"] != CODIGO_MATRIZ

    produtos = con.sql("""
        select cod_produto,
               coalesce(nullif(trim(referencia), ''), 'SKU ' || cod_produto::varchar) as referencia,
               nome, coalesce(cor, '(sem cor)') as cor, coalesce(tamanho, '(sem tamanho)') as tamanho,
               coalesce(ordem_tamanho, 999) as ordem_tamanho,
               coalesce(categoria, '(sem categoria)') as categoria,
               coalesce(colecao, '(sem coleção)') as colecao, id_colecao,
               preco_original
        from dim_produto""").df()
    estoque = con.sql("select cnpj, cod_produto, estoque, custo_medio, preco_venda from fato_estoque").df()
    vendas = con.sql("""select cnpj, cod_produto, data, tipo_movimento, quantidade, valor_liquido
                        from fato_vendas""").df()
    entradas = con.sql("select cnpj, cod_produto, data, origem from fato_entradas").df()
    mov = con.sql("""select cnpj, codigo_cliente, documento, serie, cod_produto, quantidade, data_movimento,
                            categoria_movimento
                     from fato_movimento_estoque
                     where categoria_movimento in ('transferencia_saida', 'transferencia_entrada')""").df()
    transf, _ = parear_transferencias(mov)
    fora = con.sql("""select e.cnpj, e.cod_produto, e.estoque from fato_estoque e
                      anti join dim_produto p using (cod_produto) where e.estoque <> 0""").df()
    for df in (vendas, entradas):
        df["data"] = pd.to_datetime(df["data"])
    return Base(data_ref=data_ref, lojas=lojas, produtos=produtos, estoque=estoque, vendas=vendas,
                entradas=entradas, transferencias=transf, fora_cadastro=fora)
