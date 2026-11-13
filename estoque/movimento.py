"""Etapa 1: livro-razão de movimentações de estoque (fato_movimento_estoque).

Uma linha por item movimentado (cnpj + transacao do LinxMovimento), sem cancelados/excluídos, com
categoria_movimento legível e quantidade_com_sinal (+ aumenta o saldo, - reduz, 0 não afeta).
As regras ficam em estoque/config.py; aqui só são aplicadas.
"""
import numpy as np
import pandas as pd

from . import config as C

# Ordem de prioridade das categorias (a primeira condição verdadeira vale). Ver _categorizar().
CATEGORIAS = [
    "venda", "devolucao_cliente", "troca_cliente", "compra", "transferencia_entrada",
    "transferencia_saida", "transferencia_deposito", "ajuste", "devolucao_fornecedor",
    "reserva", "nota_substitutiva", "neutro", "outros",
]


def ler_movimento_raw(con) -> pd.DataFrame:
    """LinxMovimento da raw, versão mais recente de cada item (mesmo upsert do transform.py)."""
    caminho = (C.RAW / "LinxMovimento").as_posix()
    return con.sql(f"""
    select
        _cnpj_consulta                                          as cnpj,
        try_cast(transacao as bigint)                           as transacao,
        identificador,
        trim(documento)                                         as documento,
        trim(serie)                                             as serie,
        trim(codigo_cliente)                                    as codigo_cliente,
        cast(try_cast(data_documento as timestamp) as date)     as data_documento,
        cast(try_cast(data_lancamento as timestamp) as date)    as data_lancamento,
        trim(hora_lancamento)                                   as hora_lancamento,
        try_cast(cod_produto as bigint)                         as cod_produto,
        trim(cod_barra)                                         as cod_barra,
        try_cast(quantidade as double)                          as quantidade,
        try_cast(valor_liquido as double)                       as valor_liquido,
        trim(operacao)                                          as operacao,
        coalesce(trim(tipo_transacao), '')                      as tipo_transacao,
        trim(cancelado)                                         as cancelado,
        trim(excluido)                                          as excluido,
        trim(soma_relatorio)                                    as soma_relatorio,
        trim(deposito)                                          as deposito,
        trim(cod_natureza_operacao)                             as cod_natureza_operacao,
        trim(natureza_operacao)                                 as natureza_operacao,
        trim(obs)                                               as obs,
        try_cast("timestamp" as bigint)                         as "timestamp",
        try_cast(dt_update as timestamp)                        as dt_update
    from read_parquet('{caminho}/**/*.parquet', union_by_name = true)
    qualify row_number() over (
        partition by _cnpj_consulta, transacao
        order by try_cast("timestamp" as bigint) desc, _extraido_em desc) = 1
    """).df()


def ler_naturezas(con) -> pd.DataFrame | None:
    """LinxNaturezaOperacao (cod_natureza_operacao, baixar_estoque) se tiver sido ingerida; senão None."""
    if not C.RAW_NATUREZAS.exists() or not any(C.RAW_NATUREZAS.rglob("*.parquet")):
        return None
    caminho = C.RAW_NATUREZAS.as_posix()
    df = con.sql(f"""
    select trim(cod_natureza_operacao) as cod_natureza_operacao,
           upper(trim(cast(baixar_estoque as varchar))) in ('S', '1', 'TRUE', 'T') as baixar_estoque
    from read_parquet('{caminho}/**/*.parquet', union_by_name = true)
    qualify row_number() over (partition by cod_natureza_operacao
                               order by try_cast("timestamp" as bigint) desc nulls last) = 1
    """).df()
    return df


def _categorizar(op: pd.Series, tipo: pd.Series, natureza: pd.Series) -> np.ndarray:
    troca = natureza.fillna("").str.upper().str.contains(C.PADRAO_NATUREZA_TROCA.upper(), regex=False)
    condicoes = [
        (tipo.isin(C.TIPOS_SEM_EFEITO), "reserva"),
        (op == "C", "nota_substitutiva"),
        (op == "N", "neutro"),
        ((tipo == "T") & (op == "E"), "transferencia_entrada"),
        ((tipo == "T") & (op == "S"), "transferencia_saida"),
        (tipo == "D", "transferencia_deposito"),
        (tipo == "J", "ajuste"),
        (op == "DS", "devolucao_cliente"),
        (op == "DE", "devolucao_fornecedor"),
        ((op == "S") & tipo.isin(C.TIPOS_VENDA), "venda"),
        ((op == "E") & troca, "troca_cliente"),
        ((op == "E") & tipo.isin({"", "E"}), "compra"),
    ]
    return np.select([c for c, _ in condicoes], [v for _, v in condicoes], default="outros")


def _sinal(op: pd.Series, tipo: pd.Series, baixar: pd.Series | None) -> pd.Series:
    """Sinal de cada movimento a partir das regras do config.

    `baixar` = baixar_estoque da natureza (True/False/NA). NA quer dizer que não sabemos (tabela de
    naturezas ausente ou natureza fora dela): aí vale o sinal padrão da operação.
    """
    sinal = op.map(C.SINAL_OPERACAO).fillna(0).astype(int)

    # N (neutro): só afeta quando a natureza baixa estoque; o sentido vem do tipo_transacao
    sentido_n = np.select([tipo.isin(C.TIPOS_N_ENTRADA), tipo.isin(C.TIPOS_N_SAIDA)], [1, -1], 0)
    if baixar is None:
        n_afeta = pd.Series(C.N_SEM_NATUREZA_AFETA_SALDO, index=op.index)
    else:
        n_afeta = baixar.fillna(C.N_SEM_NATUREZA_AFETA_SALDO).astype(bool)
    sinal = sinal.where(op != "N", np.where(n_afeta, sentido_n, 0))

    # Reserva nunca mexe no saldo; natureza com baixar_estoque = falso também não
    sinal = sinal.where(~tipo.isin(C.TIPOS_SEM_EFEITO), 0)
    if baixar is not None:
        sinal = sinal.where(baixar.fillna(True).astype(bool), 0)
    return sinal.astype(int)


def construir_movimento(raw: pd.DataFrame, naturezas: pd.DataFrame | None = None):
    """Aplica filtros e regras de sinal. Devolve (fato_movimento_estoque, contagens).

    `raw` precisa das colunas produzidas por ler_movimento_raw(). Função pura (sem I/O) para os testes.
    """
    cont = {"linhas_lidas": len(raw)}
    df = raw.copy()
    for col in ["operacao", "tipo_transacao", "cancelado", "excluido"]:
        df[col] = df[col].fillna("").astype(str).str.strip()

    cancelado = df["cancelado"] == "S"
    excluido = df["excluido"] == "S"
    cont["filtradas_cancelado"] = int(cancelado.sum())
    cont["filtradas_excluido_nao_cancelado"] = int((excluido & ~cancelado).sum())
    df = df[~cancelado & ~excluido].copy()
    cont["linhas_validas"] = len(df)

    if naturezas is not None:
        df = df.merge(naturezas[["cod_natureza_operacao", "baixar_estoque"]],
                      on="cod_natureza_operacao", how="left")
        baixar = df["baixar_estoque"].astype("boolean")
    else:
        df["baixar_estoque"] = pd.NA
        baixar = None

    op, tipo = df["operacao"], df["tipo_transacao"]
    df["categoria_movimento"] = _categorizar(op, tipo, df["natureza_operacao"])
    df["sinal"] = _sinal(op, tipo, baixar)
    fora = df["deposito"].isin(C.DEPOSITOS_FORA_DO_SALDO)
    df.loc[fora, "sinal"] = 0
    cont["deposito_fora_do_saldo"] = int(fora.sum())
    df["quantidade_com_sinal"] = df["sinal"] * df["quantidade"].fillna(0)
    df["afeta_saldo"] = df["sinal"] != 0

    # data em que o movimento conta no saldo (compras: data de lançamento; ver config)
    df["data_movimento"] = pd.to_datetime(df[C.COLUNA_DATA_PADRAO])
    for cat, col in C.COLUNA_DATA_POR_CATEGORIA.items():
        m = (df["categoria_movimento"] == cat) & df[col].notna()
        df.loc[m, "data_movimento"] = pd.to_datetime(df.loc[m, col])

    # saldo da implantação = primeiro "Balanço do item" de entrada de cada loja
    balanco = (df["tipo_transacao"] == "J") & (df["operacao"] == "E") & \
              (df["obs"].fillna("").str.strip() == C.OBS_BALANCO)
    data_impl = df[balanco].groupby("cnpj")["data_movimento"].min().to_dict()
    df["eh_implantacao"] = balanco & (df["data_movimento"] == pd.to_datetime(df["cnpj"].map(data_impl)))

    cont["por_categoria"] = (df.groupby("categoria_movimento")
                             .agg(linhas=("transacao", "size"), quantidade=("quantidade", "sum"),
                                  quantidade_com_sinal=("quantidade_com_sinal", "sum"))
                             .reindex(CATEGORIAS).dropna(how="all").reset_index())
    cont["neutro_por_tipo"] = (df[op == "N"].groupby("tipo_transacao")
                               .agg(linhas=("transacao", "size"), afetam_saldo=("afeta_saldo", "sum"))
                               .reset_index())
    cont["nota_substitutiva"] = int((op == "C").sum())
    cont["reserva_valida"] = int(tipo.isin(C.TIPOS_SEM_EFEITO).sum())
    cont["sem_efeito_no_saldo"] = int((~df["afeta_saldo"]).sum())
    cont["naturezas_disponiveis"] = naturezas is not None

    colunas = ["cnpj", "data_movimento", "data_documento", "data_lancamento", "hora_lancamento",
               "cod_produto", "cod_barra", "deposito", "operacao", "tipo_transacao",
               "categoria_movimento", "quantidade", "sinal", "quantidade_com_sinal", "afeta_saldo",
               "eh_implantacao", "valor_liquido", "cod_natureza_operacao", "natureza_operacao",
               "baixar_estoque", "soma_relatorio", "transacao", "identificador", "documento", "serie",
               "codigo_cliente", "obs", "timestamp", "dt_update"]
    df = df[colunas].sort_values(["cnpj", "cod_produto", "data_movimento", "transacao"],
                                 ignore_index=True)
    return df, cont
