"""Proposta de transferência (pedido T1 v3.1): Loja → Loja e Matriz → Lojas.

config.py   parâmetros (transferencias.yaml)
base.py     leitura da camada curated (saldo, vendas, entradas, transferências)
regras.py   rankings, trânsito, bloqueios e a tabela por SKU x loja (O, D, vendas, Teto de venda)
alocacao.py os dois cálculos: entre lojas (Equilíbrio) e da Matriz para as lojas
relatorio.py / saida_excel.py / saida_pdf.py  tabelas, Excel e PDFs
"""
