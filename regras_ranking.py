"""Regras do relatório de ranking mensal que precisam ser testáveis fora do gold.py
(o gold.py roda tudo no import, então funções puras ficam aqui)."""
import datetime as dt

import pandas as pd

MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto",
         "setembro", "outubro", "novembro", "dezembro"]
TOP_N = 20


def periodo_mes(data_ref: dt.date) -> tuple[dt.date, dt.date]:
    """Mês corrente da data de referência: (dia 1 do mês, data de referência).
    A data de referência é o último dia com venda, então o mês vira sozinho quando a
    primeira venda do mês seguinte chega na extração."""
    return data_ref.replace(day=1), data_ref


def rotulo_mes(data: dt.date) -> str:
    """Ex.: 2026-11-15 -> 'novembro/2026'."""
    return f"{MESES[data.month - 1]}/{data.year}"


def top_mensal(df: pd.DataFrame, n: int = TOP_N, pecas: str = "pecas",
               faturamento: str = "faturamento", referencia: str = "referencia") -> pd.DataFrame:
    """Top n por quantidade vendida no período, com a coluna 'rank' (1..n).

    Só entra quem tem venda líquida > 0. Empate em peças desempata por faturamento (maior
    primeiro) e depois por referência, para o corte em n ser sempre exato e reproduzível.
    """
    base = df[pd.to_numeric(df[pecas], errors="coerce") > 0]
    base = base.sort_values([pecas, faturamento, referencia], ascending=[False, False, True],
                            na_position="last").head(n).reset_index(drop=True)
    base.insert(0, "rank", range(1, len(base) + 1))
    return base


def top_mensal_por_loja(df: pd.DataFrame, loja: str = "loja", ordem_loja: str | None = None,
                        n: int = TOP_N, **colunas) -> pd.DataFrame:
    """top_mensal aplicado a cada loja separadamente (rank 1..n dentro da loja).

    As lojas saem na ordem de ordem_loja (ex.: código da loja) ou, sem ela, pelo nome. Loja sem
    nenhuma referência com venda líquida > 0 no período não aparece.
    """
    chave = ordem_loja or loja
    partes = [top_mensal(g, n=n, **colunas) for _, g in df.sort_values(chave).groupby(chave, sort=True)]
    partes = [p for p in partes if len(p)]
    if not partes:
        return top_mensal(df.iloc[0:0], n=n, **colunas)
    return pd.concat(partes, ignore_index=True)
