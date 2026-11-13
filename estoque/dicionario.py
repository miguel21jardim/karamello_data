"""Dicionário das colunas das tabelas de ciclo de vida (vai como aba/arquivo junto das saídas)."""
import pandas as pd

from . import config as C

_DEF = {
    # identificação
    "referencia": "Referência do produto no Microvix. É o 'modelo' (agrupa cores e tamanhos).",
    "produto": "Nome do modelo (parte comum ao nome de todos os SKUs da referência).",
    "linha": "Linha do produto (desc_linha do cadastro).",
    "categoria": "Categoria do de-para ref/categorias.csv.",
    "colecao": "Coleção do cadastro (desc_colecao).",
    "cnpj": "CNPJ da loja (só números).",
    "loja": "Código e nome da loja (ref/lojas.csv).",
    "cod_produto": "Código do SKU (referência + cor + tamanho).",
    "cor": "Cor do SKU.",
    "tamanho": "Tamanho padronizado do SKU.",
    # datas
    "data_primeira_entrada": "Primeiro dia em que o produto foi recebido: compra, implantação/ajuste ou (no nível "
                             "loja) transferência recebida. No consolidado a transferência entre lojas não conta.",
    "entrada_na_implantacao": "Sim quando a primeira entrada é o saldo da implantação do Microvix, um ajuste de "
                              "estoque, ou cai na data inicial da base. A data real de compra é desconhecida; "
                              "idade e tempo parado são um MÍNIMO.",
    "data_primeira_venda": "Primeiro dia com venda (bruta).",
    "data_ultima_venda": "Último dia com venda (bruta).",
    "data_esgotou": "Primeiro dia, depois de ter tido estoque, em que o saldo chegou ao limiar de esgotado "
                    f"(saldo <= {C.LIMIAR_ESGOTADO}).",
    # quantidades
    "quantidade_recebida": "Peças recebidas como estoque: implantação + compras + ajustes de entrada "
                           "(+ transferências recebidas no nível loja; no consolidado a transferência entre "
                           "lojas é interna e não conta).",
    "vendas_brutas": "Peças vendidas (operação S de venda).",
    "devolucoes_cliente": "Peças devolvidas por clientes (operação DS).",
    "vendas_liquidas": "Vendas brutas - devoluções de clientes. Trocas (entrada com natureza TROCA) não abatem, "
                       "igual aos relatórios atuais.",
    "trocas_cliente": "Peças que voltaram em troca (entrada com natureza TROCA NACIONAL). Somam no saldo.",
    "transferencias_entrada": "Peças recebidas de outras lojas.",
    "transferencias_saida": "Peças enviadas para outras lojas.",
    "saldo_atual": "Saldo reconstruído na data de referência (negativo conta como 0).",
    # taxas
    "sell_through": "Vendas líquidas / quantidade recebida (saldo inicial + entradas), desde a primeira entrada.",
    **{f"sell_through_{n}d": f"Sell-through nos primeiros {n} dias a partir da primeira entrada "
                             f"(vendas líquidas / recebido nesses {n} dias). Vazio se o produto ainda não "
                             f"completou {n} dias." for n in C.JANELAS_SELL_THROUGH},
    "dias_ate_esgotar": "Dias entre a primeira entrada e a data em que esgotou. Vazio se nunca esgotou.",
    "dias_em_estoque": "Dias com saldo > 0.",
    "dias_em_ruptura": "Dias com saldo zerado depois de ter tido estoque.",
    "idade_estoque_dias": "Data de referência - data da primeira entrada.",
    "dias_desde_ultima_venda": "Data de referência - última venda (só para quem tem saldo > 0).",
    "velocidade_venda_dia": "Vendas líquidas / dias em estoque (peças por dia com o produto disponível).",
    "vendas_liquidas_janela": "Vendas líquidas na janela da cobertura (últimos 30 dias, ou desde a primeira venda "
                              "da coleção se ela vende há menos tempo, igual ao gold.py).",
    "venda_media_dia": "Vendas líquidas da janela / dias da janela.",
    "cobertura_dias": "Saldo atual / venda média diária. 0 se não tem saldo; vazio se não vendeu na janela.",
    "classificacao_cobertura": f"Baixa < {C.COB_BAIXA} dias · Adequada {C.COB_BAIXA} a {C.COB_EXCESSO} · "
                               f"Excesso > {C.COB_EXCESSO} (ideal ~{C.COB_IDEAL}) · Sem venda.",
    "classificacao_ciclo_vida": (
        f"Primeira regra que bater: sem_recebimento (não recebeu nem vendeu no período) · novo (idade < "
        f"{C.DIAS_NOVO} dias e ainda sem venda) · sem_venda (recebeu e nunca vendeu) · parado (saldo > 0 e sem "
        f"venda há mais de {C.DIAS_PARADO} dias) · esgotou_rapido (esgotou em até {C.DIAS_ESGOTOU_RAPIDO} dias "
        f"da primeira entrada) · parado (saldo > 0 e nenhuma venda na janela) · lento (cobertura > "
        f"{C.COB_EXCESSO} dias) · saudavel (o resto)."),
    # semanal
    "semana_inicio": "Segunda-feira da semana.",
    "semana": "Semana ISO (ano-Snúmero).",
    "dias_na_semana": "Dias da semana com dado (a primeira e a última semana podem ser parciais).",
    "saldo_medio": "Média do saldo diário (fechamento) na semana.",
    "saldo_final": "Saldo no último dia da semana.",
    "entradas": "Peças recebidas na semana (mesma regra de quantidade_recebida).",
}

_TABELAS = {
    "ciclo_vida_produto": "Uma linha por modelo (referência), todas as lojas somadas.",
    "ciclo_vida_produto_loja": "Uma linha por modelo x loja.",
    "ciclo_vida_sku": "Uma linha por SKU (cor/tamanho) x loja.",
    "evolucao_estoque_semanal": "Modelo x semana, todas as lojas somadas (curva de vida do produto).",
    "evolucao_estoque_semanal_loja": "Modelo x loja x semana.",
}


def dicionario(tabelas: dict[str, pd.DataFrame]) -> pd.DataFrame:
    linhas = []
    for nome, df in tabelas.items():
        linhas.append({"tabela": nome, "coluna": "(tabela)", "definicao": _TABELAS.get(nome, "")})
        for col in df.columns:
            linhas.append({"tabela": nome, "coluna": col, "definicao": _DEF.get(col, "")})
    return pd.DataFrame(linhas)
