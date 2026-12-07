"""Configuração do histórico de estoque e do ciclo de vida: caminhos, regras de sinal e limiares.

Toda regra de negócio ajustável fica aqui. A lógica (movimento.py, saldo.py, validacao.py, ciclo_vida.py)
só lê estes valores.
"""
from pathlib import Path

# ---------------------------------------------------------------------------
# Caminhos (relativos à raiz do repositório, para rodar de qualquer pasta)
# ---------------------------------------------------------------------------
RAIZ = Path(__file__).resolve().parent.parent
RAW = RAIZ / "data" / "raw"
CURATED = RAIZ / "data" / "curated"
GOLD = RAIZ / "data" / "gold"
# Uma pasta por relatório em data/gold; cada uma com uma subpasta parquet/ (cópias para o Power BI)
GOLD_VALIDACAO = GOLD / "validacao_estoque"      # validacao_saldo_estoque.xlsx
GOLD_CICLO_VIDA = GOLD / "ciclo_vida"            # ciclo_vida_*.xlsx e dicionario_ciclo_vida.xlsx
GOLD_EVOLUCAO = GOLD / "evolucao_estoque"        # evolucao_estoque_semanal*.xlsx
REF = RAIZ / "ref"

# Tabelas opcionais da raw. Se não existirem, o script avisa e segue com o comportamento padrão.
RAW_NATUREZAS = RAW / "LinxNaturezaOperacao"        # campo baixar_estoque
RAW_INVENTARIO = RAW / "LinxProdutosInventario"     # foto do estoque numa data

# ---------------------------------------------------------------------------
# Etapa 1 - regras de sinal do livro-razão (fato_movimento_estoque)
# ---------------------------------------------------------------------------
# Sinal por operação do Microvix: +1 aumenta o saldo, -1 reduz, 0 não afeta.
SINAL_OPERACAO = {
    "E": +1,    # Entrada
    "S": -1,    # Saída
    "DE": -1,   # Devolução de entrada (volta ao fornecedor)
    "DS": +1,   # Devolução de saída (cliente devolveu)
    "N": 0,     # Neutro: só afeta via tipo_transacao + baixar_estoque (ver abaixo)
    "C": 0,     # Nota substitutiva de CF: ignorada para não contar em dobro
}

# Tipos de transação que nunca afetam o saldo, qualquer que seja a operação.
TIPOS_SEM_EFEITO = {"R"}    # R = reserva de estoque

# Depósitos que não entram no saldo (estoque não vendável). Validado nos dados: o saldo do Microvix
# (LinxProdutosDetalhes.quantidade) não conta o depósito de defeituosos. Uma transferência do depósito
# 1 para ele vira saída do saldo; a volta vira entrada.
DEPOSITOS_FORA_DO_SALDO = {"2 - Devolvidos (com defeito)"}

# Operação N (neutro): só mexe no saldo se a natureza tiver baixar_estoque verdadeiro.
# Nesse caso o sentido vem do tipo_transacao.
TIPOS_N_ENTRADA = {"E"}
TIPOS_N_SAIDA = {"S", "P", "A", "M", "V"}
# Sem a LinxNaturezaOperacao não dá para saber o baixar_estoque: N fica sem efeito (e é contado no log).
N_SEM_NATUREZA_AFETA_SALDO = False

# Tipos de transação de saída que são venda (Microvix: S, P, A e M; V e vazio aparecem nos dados da
# Karamello e já são venda no transform.py).
TIPOS_VENDA = {"", "S", "V", "P", "A", "M"}

# Trocas de cliente chegam como ENTRADA com esta natureza. Decisão do negócio: categoria própria
# (troca_cliente), soma no saldo e abate das vendas líquidas, como no Microvix e na fato_vendas (desde
# 07/12/2026; antes a troca não abatia e a peça nova da troca inflava a venda).
PADRAO_NATUREZA_TROCA = "TROCA"

# Observação dos ajustes de balanço; o primeiro "Balanço do item" de cada loja é o saldo da implantação
# do Microvix (mesma regra do transform.py / fato_entradas).
OBS_BALANCO = "Balanço do item"

# Data usada para posicionar o movimento no tempo, por categoria. As compras têm data_documento = data
# de emissão da NF do fornecedor (até 5 meses antes); a mercadoria entra no estoque na data_lancamento.
# Para o resto, data_documento (a mesma dos relatórios de venda).
COLUNA_DATA_PADRAO = "data_documento"
COLUNA_DATA_POR_CATEGORIA = {"compra": "data_lancamento"}

# ---------------------------------------------------------------------------
# Etapa 2 - saldo diário
# ---------------------------------------------------------------------------
# Chave do saldo. Para abrir também por depósito, rode com --por-deposito (acrescenta "deposito").
CHAVE_SALDO = ["cnpj", "cod_produto"]

# ---------------------------------------------------------------------------
# Etapa 3 - validação
# ---------------------------------------------------------------------------
TOLERANCIA_QTD = 0.001          # diferença menor que isso conta como "bate"
ACURACIA_MINIMA = 0.95          # abaixo disso o script para antes da Etapa 4 (use --forcar para seguir)
TOP_DIVERGENCIAS = 50
DIAS_TRANSITO = 7               # transferência sem entrada no destino há até N dias = em trânsito

# ---------------------------------------------------------------------------
# Etapa 4 - ciclo de vida
# ---------------------------------------------------------------------------
JANELA_VENDA_MEDIA = 30         # mesma janela da cobertura do gold.py
COB_BAIXA = 20                  # cobertura (dias) abaixo disso: baixa
COB_IDEAL = 40
COB_EXCESSO = 45                # acima disso: excesso -> "lento"
JANELAS_SELL_THROUGH = [30, 60, 90]

LIMIAR_ESGOTADO = 0             # saldo <= isto conta como esgotado / ruptura

# Classificação do ciclo de vida (avaliada nesta ordem; a primeira regra que bater vale):
#   sem_recebimento não recebeu nem vendeu no período (ex.: só entrou por troca)
#   novo           idade < DIAS_NOVO e ainda sem venda (cedo demais para julgar)
#   sem_venda      recebeu e nunca vendeu
#   parado         saldo > 0 e sem venda há mais de DIAS_PARADO dias (vem antes de esgotou_rapido:
#                  descreve o estado atual, mesmo que o primeiro lote tenha esgotado rápido)
#   esgotou_rapido esgotou em até DIAS_ESGOTOU_RAPIDO dias desde a primeira entrada
#   parado         (também) saldo > 0 sem nenhuma venda na janela da cobertura
#   lento          cobertura atual > COB_EXCESSO dias
#   saudavel       o resto (vende num ritmo compatível com o estoque, ou esgotou no tempo normal)
DIAS_NOVO = 7
DIAS_ESGOTOU_RAPIDO = 30        # X: esgotar em até 30 dias = vendeu mais rápido que a cobertura ideal (~40)
DIAS_PARADO = 30                # Y: 30 dias sem venda = a janela inteira da venda média zerada
