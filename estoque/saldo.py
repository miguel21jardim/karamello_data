"""Etapa 2: saldo diário reconstruído (fato_saldo_diario).

Grão: dia x CNPJ x SKU (cod_produto) [x depósito, opcional]. O saldo de fechamento é a soma acumulada
da quantidade_com_sinal desde a primeira movimentação da chave, partindo de zero. Só há linhas da
primeira movimentação até a data final; dias sem movimento repetem o saldo anterior (forward-fill).
"""
import duckdb
import pandas as pd

from . import config as C

# Colunas de fluxo do dia (todas em peças, positivas, exceto movimento_liquido e ajustes_liquidos)
FLUXOS = {
    "entradas": "sum(q) filter (where q > 0)",
    "saidas": "-sum(q) filter (where q < 0)",
    "vendas_brutas": "-sum(q) filter (where cat = 'venda')",
    "devolucoes_cliente": "sum(q) filter (where cat = 'devolucao_cliente')",
    "vendas_liquidas": "-sum(q) filter (where cat in ('venda', 'devolucao_cliente', 'troca_cliente'))",
    "trocas_cliente": "sum(q) filter (where cat = 'troca_cliente')",
    "compras": "sum(q) filter (where cat = 'compra')",
    "devolucoes_fornecedor": "-sum(q) filter (where cat = 'devolucao_fornecedor')",
    "transferencias_entrada": "sum(q) filter (where cat = 'transferencia_entrada')",
    "transferencias_saida": "-sum(q) filter (where cat = 'transferencia_saida')",
    "implantacao": "sum(q) filter (where eh_implantacao)",
    "ajustes_entrada": "sum(q) filter (where cat = 'ajuste' and q > 0 and not eh_implantacao)",
    "ajustes_saida": "-sum(q) filter (where cat = 'ajuste' and q < 0)",
    "movimento_liquido": "sum(q)",
}


def saldo_diario(mov: pd.DataFrame, data_fim, chave=None) -> pd.DataFrame:
    """fato_saldo_diario a partir do fato_movimento_estoque.

    Só entram movimentos com afeta_saldo e data_movimento <= data_fim.
    """
    chave = list(chave or C.CHAVE_SALDO)
    data_fim = pd.Timestamp(data_fim).date()
    k = ", ".join(chave)
    con = duckdb.connect()
    con.register("mov", mov)
    fluxos = ",\n        ".join(f"coalesce({expr}, 0) as {nome}" for nome, expr in FLUXOS.items())
    fluxos_cal = ", ".join(f"coalesce(d.{n}, 0) as {n}" for n in FLUXOS)
    df = con.sql(f"""
    with m as (
        select {k}, cast(data_movimento as date) as data, quantidade_com_sinal as q,
               categoria_movimento as cat, coalesce(eh_implantacao, false) as eh_implantacao
        from mov
        where afeta_saldo and cast(data_movimento as date) <= DATE '{data_fim}'
    ), d as (
        select {k}, data,
        {fluxos}
        from m group by all
    ), lim as (
        select {k}, min(data) as ini from d group by all
    ), cal as (
        select {k}, cast(unnest(generate_series(ini, DATE '{data_fim}', interval 1 day)) as date) as data
        from lim
    )
    select {", ".join("cal." + c for c in chave)}, cal.data, {fluxos_cal},
           sum(coalesce(d.movimento_liquido, 0)) over (
               partition by {", ".join("cal." + c for c in chave)} order by cal.data
               rows between unbounded preceding and current row) as saldo_fechamento
    from cal left join d using ({k}, data)
    order by {k}, data
    """).df()
    con.close()
    df.insert(len(chave) + 1, "saldo_abertura", df["saldo_fechamento"] - df["movimento_liquido"])
    df["data"] = pd.to_datetime(df["data"])
    return df
