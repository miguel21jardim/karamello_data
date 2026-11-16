"""Regras do relatório de cobertura que precisam ser testáveis fora do gold.py
(o gold.py roda tudo no import, então funções puras ficam aqui)."""
import pandas as pd


def somente_com_estoque(df: pd.DataFrame, coluna: str = "estoque") -> tuple[pd.DataFrame, int]:
    """Mantém só as linhas com estoque estritamente maior que 0 (zero, negativo e vazio saem).

    Devolve (df filtrado com índice refeito, quantidade de linhas removidas). O índice é
    refeito para que vetores pegos depois por posição (ex.: destaque amarelo) fiquem alinhados.
    """
    manter = pd.to_numeric(df[coluna], errors="coerce") > 0
    return df[manter].reset_index(drop=True), int((~manter).sum())
