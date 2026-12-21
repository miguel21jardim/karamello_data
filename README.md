# Karamello Data

Pipeline de dados da rede de lojas Karamello. Extrai vendas, produtos e estoque do ERP **Linx Microvix**
(WebApi de Saída Padrão), organiza tudo em camadas Parquet e gera relatórios em Excel e PDF para a gestão
de estoque, de vendas e da equipe de vendas, rodando todo dia por uma rotina agendada. Além disso tem um
dashboard local (Streamlit) de performance de produto, a exportação da base de clientes para o **Nuvem
Marketing** (Nuvemshop), scripts para conferir e migrar o cadastro de clientes legado (Alterdata) para o
Microvix e uma pasta de análises ad hoc.

## Fluxo

```
Microvix (API)  ──extract.py──▶  data/raw       (Parquet bruto, incremental por timestamp)
                                    │
                           transform.py
                                    ▼
                                 data/curated   (fato_vendas, fato_estoque, dim_produto, dim_loja, ...)
                                    │
     gold.py · estoque_loja_colecao.py · relatorio_excel.py · estoque_historico.py · proposta_transferencia.py
     comparativo_diario.py · performance_vendedoras.py · pdf_relatorios.py
                                    ▼
                                 data/gold/<relatório>/   (Excel, PDF e, quando há, parquet/)
                                    │
                          limpar_saidas.py   (apaga as saídas com data antigas; retencao.yaml)

Fora do pipeline (rodam à mão):
  exportar_contatos_nube.py   cadastro de clientes (Microvix + Alterdata) → data/gold/marketing_nube/
  crm_clientes.py             CRM: clientes, segmentos e carteiras → data/curated/dim_cliente, data/gold/crm/
  crm_listas.py               CRM: listas da semana das vendedoras (PDF com link do WhatsApp) → data/gold/crm/listas/
  dashboards/                 Streamlit local sobre data/curated
  adhoc/                      análises pontuais (DuckDB, só leitura de curated e gold)
```

Todas as saídas para o negócio ficam em `data/gold`, **uma pasta por relatório** (lista em `caminhos.py`):

| Pasta em `data/gold/` | Gerado por | Arquivos |
|---|---|---|
| `ranking_produtos/` | `gold.py`, `pdf_relatorios.py` | `01_ranking_produtos.xlsx`, `01_ranking_produtos_lojas.xlsx`, `ranking_produtos[_lojas]_AAAA-MM-DD.pdf` |
| `cobertura/` | `gold.py`, `pdf_relatorios.py` | `02_cobertura.xlsx`, `cobertura_estoque_AAAA-MM-DD.pdf` |
| `vendas_tamanho_linha/` | `gold.py` | `03_vendas_tamanho_linha.xlsx` |
| `ameacas_ruptura/` | `gold.py` | `04_ameacas_ruptura.xlsx` |
| `valor_medio/` | `gold.py` | `05_valor_medio.xlsx` |
| `estoque_loja_colecao/` | `estoque_loja_colecao.py`, `pdf_relatorios.py` | `06_estoque_loja_colecao.xlsx`, `estoque_loja_colecao_AAAA-MM-DD.pdf` |
| `relatorio_karamello/` | `relatorio_excel.py` | `relatorio_karamello_AAAA-MM-DD.xlsx` |
| `comparativo_diario/` | `comparativo_diario.py` | `comparativo_diario_AAAA-MM_AAAA-MM-DD.xlsx` e `.pdf` (rede) e `comparativo_diario_lojas_AAAA-MM_AAAA-MM-DD.xlsx` e `.pdf` (uma página por loja) |
| `validacao_estoque/` | `estoque_historico.py` | `validacao_saldo_estoque.xlsx`, `parquet/` |
| `ciclo_vida/` | `estoque_historico.py` | `ciclo_vida_produto.xlsx`, `_produto_loja`, `_sku`, `dicionario_ciclo_vida.xlsx`, `parquet/` |
| `evolucao_estoque/` | `estoque_historico.py` | `evolucao_estoque_semanal.xlsx` e `_loja`, `parquet/` |
| `performance_vendedoras/` | `performance_vendedoras.py` | `performance_vendedoras.xlsx` |
| `transferencias/` | `proposta_transferencia.py` | `proposta_transferencia_AAAA-MM-DD.xlsx`, `transferencia_lojas_*.pdf`, `transferencia_matriz_*.pdf` |
| `crm/` | `crm_clientes.py`, `crm_listas.py` (fora do pipeline por enquanto) | `clientes_segmentos.parquet`, `crm_clientes.xlsx`; `listas/AAAA-MM-DD/` (PDF por vendedora, Excel por loja, `lista_semana.parquet`) e `listas/historico.parquet` |
| `marketing_nube/` | `exportar_contatos_nube.py` (fora do pipeline) | `contatos_nube_AAAA-MM-DD.csv`, `exclusoes_AAAA-MM-DD.xlsx` |

Arquivos de **nome fixo** são sobrescritos a cada execução (nome fixo para quem lê sempre o mesmo caminho).
Arquivos **com data** guardam as últimas rodadas e são limpos pelo `limpar_saidas.py` (ver [Limpeza das saídas](#limpeza-das-saídas-com-data)).

> **Mudança de dez/2026:** antes, os relatórios ficavam soltos em `data/gold/`, os PDFs em `data/gold/pdf/`,
> os Parquet em `data/gold/parquet/` e o relatório Karamello e o comparativo em `saidas/`. O
> `migrar_saidas.py` move o histórico para a pasta de cada relatório (`python migrar_saidas.py` mostra,
> `--executar` move).

## Scripts

| Script | O que faz |
|---|---|
| `run_pipeline.py` | Orquestra a rotina completa (extract → transform → relatórios → pdf → limpeza) com dependências entre etapas, status por etapa, log enxuto + log de detalhe, trava e código de saída. `run_pipeline.bat` (Windows) e `run_pipeline.sh` (Linux) são os pontos de entrada; `agendar_tarefa.ps1` registra a tarefa no Agendador do Windows e `agendar_tarefa.sh` no crontab do Linux. Ver [Rotina de atualização](#rotina-de-atualização-run_pipeline). |
| `caminhos.py` / `log_etapa.py` | Caminhos do projeto (camadas e pastas dos relatórios) e convenção de saída das etapas (`AVISO:`, `ALERTA:`, `ERRO:`, `--detalhe`). |
| `limpar_saidas.py` | Apaga as saídas com data antigas em `data/gold/<relatório>/` e os logs antigos, pelas regras de `retencao.yaml`. Roda no fim do pipeline. |
| `migrar_saidas.py` | Migração única do layout antigo (`saidas/`, `data/gold/pdf`, `data/gold/parquet`) para uma pasta por relatório. |
| `client.py` | Cliente mínimo da WebApi Microvix: monta o XML, faz a chamada e converte o retorno em DataFrame. |
| `extract.py` | Extração para a camada raw. Etapas: `lojas`, `produtos`, `movimento`, `estoque`, `vendedores`, `clientes` ou `tudo`. `clientes` busca no `LinxClientesFornec` só o que mudou desde o último `timestamp` e atualiza o snapshot `data/raw/LinxClientesFornec/clientes.parquet` (o mesmo arquivo do `verificar_clientes.py` e do `exportar_contatos_nube.py`); no `tudo`, uma falha nela só gera aviso, sem derrubar a extração. A primeira carga de movimento vai mês a mês; depois é incremental pelo `timestamp`, guardado em `data/state.json`. |
| `transform.py` | Monta a camada curated com DuckDB: dedup pela versão mais recente, regras de venda (vendas − devoluções − trocas, valor = `valor_total` do Microvix), de-paras de `ref/` e pendências de cadastro (só aparecem quando existem). `--detalhe` mostra vendas por mês e por loja para conferir com o Microvix. |
| `gold.py` | Relatórios de estoque da coleção atual: ranking mensal de produtos (top 20), cobertura, vendas por tamanho/linha, ameaças de ruptura e valor médio. |
| `estoque_loja_colecao.py` | Estoque atual de cada loja por coleção (peças, valor a preço de venda e valor a custo), com toda coleção do cadastro aparecendo para toda loja (zerada quando não há estoque, inclusive coleção sem nenhuma peça na rede) e totais por loja e da rede. Abas Por loja, Peças, Valor, Base (os dados em formato de tabela) e NOTAS. Roda no pipeline como etapa `estoque_colecao` (`run_pipeline.bat --so estoque_colecao`). Testes: `python -m unittest tests.test_estoque_loja_colecao -v`. |
| `relatorio_excel.py` | Relatório Excel formatado de vendas para o negócio (`data/gold/relatorio_karamello/`). |
| `pdf_relatorios.py` | PDF dos relatórios de ranking, de cobertura e de estoque por loja e coleção para imprimir e mandar por WhatsApp (LibreOffice headless), na pasta de cada relatório. Ver [PDF dos relatórios](#pdf-dos-relatórios). |
| `estoque_historico.py` | Histórico de estoque: livro-razão de movimentações, saldo diário reconstruído, validação contra o Microvix e ciclo de vida dos produtos. Lógica em `estoque/`, regras e limiares em `estoque/config.py`. Detalhes na seção [Histórico de estoque e ciclo de vida](#histórico-de-estoque-e-ciclo-de-vida). |
| `proposta_transferencia.py` | Proposta de transferência (pedido T1 v3.1): Loja → Loja e Matriz → Lojas, em um Excel e dois PDFs. Lógica em `transferencias/`, parâmetros em `transferencias.yaml`. Detalhes na seção [Proposta de transferência entre lojas](#proposta-de-transferência-entre-lojas). |
| `comparativo_diario.py` | Vendas dia a dia do mês atual x mesmo mês do ano anterior (valor, peças, acumulado e variação), com dados **até o dia anterior**, em `data/gold/comparativo_diario/comparativo_diario_AAAA-MM_AAAA-MM-DD.xlsx` e `.pdf` (A4 paisagem, uma página; PDF pelo LibreOffice, como o `pdf_relatorios.py`). Roda todo dia como etapa `comparativo` do pipeline (`run_pipeline.bat --so comparativo`). O ano anterior vem da `fato_vendas` quando ela cobre o mês; antes de jul/2027, da extração de vendas do Alterdata (`data/raw/import/extracao_vendas.xlsx`, colunas `VEN_*`: natureza 41 soma e 21 (devolução) subtrai, valor = `VEN_LIQUIDO`, sem a filial 05 Atacado e sem lançamentos de acerto com valor por peça acima de 3x o preço de tabela; a primeira leitura grava um cache em `data/curated/alterdata_extracao_vendas.parquet`, refeito quando o xlsx muda). **Por loja**: na mesma etapa sai também `comparativo_diario_lojas_AAAA-MM_AAAA-MM-DD.xlsx` e `.pdf`, com uma aba/página por loja do `dim_loja` (a Matriz inclui o e-commerce), com as mesmas regras e números que somam a rede. No ano anterior do Alterdata, a loja vem da filial, ligada pelo CNPJ do cadastro de filiais `data/raw/import/extracao_filial.xlsx` (`FIL_CODIGO` → `FIL_CGC` = `cnpj` do `dim_loja`; a filial 23 E-commerce tem o CNPJ da Matriz); filial sem loja conta só na rede, com aviso, e sem o cadastro as lojas saem sem o ano anterior. Uso: `python comparativo_diario.py [--mes 2026-12] [--ate AAAA-MM-DD] [--legado arquivo.xlsx] [--filiais cadastro.xlsx] [--sem-pdf]`. Testes: `python -m unittest tests.test_comparativo_diario -v`. |
| `performance_vendedoras.py` | Performance de vendedoras (V1, para os donos): vendedora × loja × mês com faturamento líquido, cupons, ticket, peças por cupom, desconto médio realizado, devoluções e trocas, participação na loja e variação contra o mês anterior, mais o ranking do mês (lojas físicas somadas; e-commerce e venda sem vendedora fora do ranking). Devolução e troca ficam com quem lançou. Nomes vêm da `dim_vendedor` (`python extract.py vendedores` + `transform.py`, cadastro sem CPF/telefone/e-mail). Sem meta, comissão e margem nesta versão. Uso: `python performance_vendedoras.py [--mes 2026-11]`. Etapa `vendedoras` do pipeline. Testes: `python -m unittest tests.test_performance_vendedoras -v`. |
| `exportar_contatos_nube.py` | CSV de contatos para importar no Nuvem Marketing (Nuvemshop), em `data/gold/marketing_nube/`. Entradas: cadastro do Microvix (`LinxClientesFornec`), cadastro do Alterdata (`data/raw/import/extracao_clientes.xlsx`) e vendas do Microvix (`LinxMovimento`, para a loja e a última compra). Usa o e-mail do Microvix e, se não for válido, o do Alterdata, casando por CPF/CNPJ; corrige erros comuns de domínio (`gmai.com` → `gmail.com` etc.); exclui e-mails falsos, descartáveis, gerados automaticamente e internos, e pessoa jurídica; deixa um contato por e-mail (o de compra mais recente). Cada cadastro descartado vai para `exclusoes_AAAA-MM-DD.xlsx` com o motivo. Uso: `python exportar_contatos_nube.py [--atualizar] [--nuvem contatos-da-nuvemshop.csv] [--data AAAA-MM-DD]` (`--atualizar` baixa o cadastro do Microvix de novo; `--nuvem` exclui quem recusou marketing na Nuvemshop). **Não abra e salve o CSV no Excel**: o Excel em português regrava com `;` e a importação quebra. Não roda no pipeline. |
| `crm_clientes.py` | CRM, etapas 2 a 4 da estratégia de 18/12/2026. Monta a `data/curated/dim_cliente.parquet` (todo cadastro do Microvix com celular normalizado para WhatsApp, e-mail válido, aniversário, última compra e atacado do Alterdata pelo CPF, e as flags que tiram a cliente do CRM: consumidor final, funcionária pelo CPF das vendedoras do Alterdata, coringa e opt-out) e os segmentos em `data/gold/crm/clientes_segmentos.parquet` e `crm_clientes.xlsx` (Resumo por segmento x loja, Carteiras por vendedora x segmento, Clientes sem CPF, Notas). Segmentos, na ordem: Fora do CRM, Revendedora, VIP (10% de maior valor em 365 dias e compra até 180 dias), Nova (1 compra até 60 dias, sem compra no Alterdata), Ativa (até 180), Em risco (até 365), Inativa (até 730), Adormecida, Sem compra. Carteira (`crm/carteira.py`): a cliente fica com a vendedora que mais vendeu para ela em 12 meses (empate: a da última compra); vendedora desligada, sem 10 cupons nos últimos 60 dias ou usuário genérico (Sistema) tem as clientes redistribuídas para a colega da loja com a menor carteira; e-commerce, revendedoras e clientes só com histórico no Alterdata ficam na carteira da loja, e cadastro com loja MATRIZ ou vazia sem compra no Microvix fica "Sem loja". Cortes e parâmetros em `crm.yaml`; lógica em `crm/`. Precisa da `fato_vendas` com `cod_cliente` e do `extract.py clientes`. Uso: `python crm_clientes.py [--sem-alterdata]`. Testes: `python -m unittest tests.test_crm -v`. Não roda no pipeline ainda. |
| `crm_listas.py` | CRM, etapa 5. Lista da semana de cada vendedora a partir dos segmentos e carteiras (rode o `crm_clientes.py` antes). Motivos, por prioridade: aniversário na semana, agradecer a 1ª compra (Nova, 2 a 8 dias), convite para a 2ª compra (Nova, dias 21 a 30), VIP com peça nova no tamanho dela, Ativa/Em risco com peça nova no tamanho e na categoria preferidos (peça nova = chegou na loja por compra ou transferência nos últimos 14 dias e tem estoque, de `fato_entradas` e `fato_estoque`), marco de 120 ou 180 dias sem compra e, se sobrar espaço, reativação de Inativas. Até 15 contatos por dia de segunda a sábado, a mesma cliente no máximo a cada 14 dias, só com celular válido; clientes da carteira da loja vão para a vendedora com mais espaço. 10% das escolhidas são sorteadas para o grupo de controle (não são chamadas; servem para a medição). Saída em `data/gold/crm/listas/AAAA-MM-DD/` (segunda-feira): um PDF por vendedora, por dia, com nome, celular, motivo, última compra, peça sugerida e o link "Abrir conversa" (wa.me com a mensagem pronta), um Excel por loja para a gerente (com o controle e a mensagem) e `lista_semana.parquet`; a semana entra em `listas/historico.parquet` (rodar de novo a mesma semana substitui). Sem CPF. Mensagens e limites em `crm.yaml`; lógica em `crm/listas.py`; PDF pelo LibreOffice (mesma função do `pdf_relatorios.py`). Uso: `python crm_listas.py [--semana AAAA-MM-DD] [--sem-pdf] [--simular]`. Não roda no pipeline ainda. |
| `dashboards/` | Dashboard de performance de produto (Streamlit): produtos, tamanhos, categorias e cores. Abrir com `dashboards\abrir_dashboard.bat`. Detalhes em `dashboards/README.md`. |
| `check.py` | Conferência rápida da camada raw (usada para validar as regras de venda). |
| `conferir_referencia.py` | Diagnóstico de estoque de uma referência por variação e loja. Uso: `python conferir_referencia.py 012127` |
| `verificar_clientes.py` | Compara a base de clientes legada com o cadastro do Microvix (`--atualizar` baixa o cadastro de novo). |
| `importar_clientes.py` | Converte os clientes não encontrados para a planilha de importação do Microvix (gera um lote de teste com 10 clientes). |

## Regras de negócio principais

- **Venda** = operação `S` com `tipo_transacao` vazio, `S` ou `V`. **Devolução** = operação `DS`, que entra com valor negativo.
  Ficam de fora transferências, ajustes, reservas e documentos cancelados ou excluídos.
- **Ranking de produtos** (`01_ranking_produtos.xlsx`) = top 20 referências da coleção atual por peças vendidas
  no **mês corrente** (dia 1 até o último dia com venda; muda de mês sozinho). Empate: maior faturamento,
  depois referência. Estoque atual = posição de hoje.
- **Ranking de produtos por loja** (`01_ranking_produtos_lojas.xlsx`) = o mesmo ranking, com as mesmas regras
  aplicadas a cada loja: top 20 de cada loja no mês, com vendas e estoque atual só da loja.
- **Cobertura (dias)** = estoque atual ÷ venda média diária dos últimos 30 dias.
  Baixa: menos de 20 dias · Adequada: de 20 a 45 · Excesso: mais de 45.
  O relatório de cobertura (`02_cobertura.xlsx`, abas Cobertura e Resumo) lista só referências com
  **estoque atual > 0**; as que estão sem estoque e ainda vendem aparecem nas ameaças de ruptura (`04`).
- **Data de entrada no estoque** = primeira entrada da referência em qualquer loja (`fato_entradas`, operação `E`).
  **Dias em estoque** = data de referência do relatório − data de entrada. Quando a primeira entrada é o saldo
  da implantação do Microvix (primeiro "Balanço do item" de cada loja), a célula fica destacada em amarelo.
- **Data da última venda** = última data com venda da referência (`fato_vendas`).
- **Ameaça de ruptura** = referência + tamanho com cobertura abaixo de 20 dias, por loja e no consolidado.
- **Coleção atual** = maior `id_colecao` entre as coleções que venderam nos últimos 30 dias (dá para forçar com `--colecao`).

## Histórico de estoque e ciclo de vida

O Microvix só entrega o saldo **atual**. O `estoque_historico.py` reconstrói o saldo de cada dia somando as
movimentações do `LinxMovimento` e, a partir dele, calcula métricas de ciclo de vida dos produtos.

```bash
python estoque_historico.py                       # coleção atual (mesma detecção do gold.py)
python estoque_historico.py --colecao "VERAO 26"  # força uma coleção
python estoque_historico.py --todas-colecoes      # todas as coleções
python estoque_historico.py --por-deposito        # grava também o saldo diário por depósito
python estoque_historico.py --detalhe             # + contagens, hipóteses de divergência e premissas
python -m unittest discover -s tests -v           # testes das regras (dados sintéticos)
```

Também roda como etapa `estoque` do `run_pipeline.py` (`run_pipeline.bat --so estoque`). Reprocessa tudo a
cada execução (leva uns 20 segundos).

| Saída | O que é |
|---|---|
| `data/curated/fato_movimento_estoque.parquet` | Livro-razão: um item movimentado por linha, com `categoria_movimento` e `quantidade_com_sinal` |
| `data/curated/fato_saldo_diario.parquet` | Dia x CNPJ x SKU: saldo de abertura e fechamento, entradas, saídas, vendas brutas/líquidas, devoluções, trocas, compras, transferências e ajustes |
| `data/gold/validacao_estoque/validacao_saldo_estoque.xlsx` | Saldo reconstruído x saldo do Microvix, hipóteses das divergências, saldos negativos, transferências sem par, balanços, vendas x `fato_vendas` |
| `data/gold/ciclo_vida/ciclo_vida_produto.xlsx` | Modelo (referência) consolidado, com abas de dicionário e parâmetros |
| `data/gold/ciclo_vida/ciclo_vida_produto_loja.xlsx` / `ciclo_vida_sku.xlsx` | Modelo x loja / SKU x loja |
| `data/gold/evolucao_estoque/evolucao_estoque_semanal.xlsx` (e `_loja`) | Curva de vida: modelo x semana com saldo médio, entradas, vendas líquidas e cobertura |
| `data/gold/ciclo_vida/dicionario_ciclo_vida.xlsx` | Definição de cada coluna |
| `data/gold/<pasta>/parquet/*.parquet` | As mesmas tabelas em Parquet, para leitura por outras ferramentas, na pasta de cada relatório |

As planilhas novas têm o cabeçalho na linha 1 (sem título acima), para serem lidas como tabela sem ajuste.

**Regras do livro-razão** (todas em `estoque/config.py`):

- Saem cancelados e excluídos (estado atual do registro, depois do upsert pelo `timestamp`).
- Sinal: `E` +, `S` −, `DE` −, `DS` +. `N` (neutro) só mexe no saldo se a natureza tiver `baixar_estoque`;
  `C` (nota substitutiva) é ignorada. Reserva (`tipo_transacao` R) não mexe no saldo.
- Categorias: venda, devolucao_cliente, troca_cliente, compra, transferencia_entrada/saida,
  transferencia_deposito, ajuste, devolucao_fornecedor, reserva, nota_substitutiva, neutro, outros.
- **Vendas líquidas = vendas − devoluções (DS) − trocas** (entrada com natureza TROCA NACIONAL), como no
  Microvix e na `fato_vendas`. A troca soma no saldo (a peça volta) e a peça nova sai como venda. A validação
  confere que as vendas líquidas do livro-razão batem peça a peça com a `fato_vendas`.
- Compras entram no saldo na `data_lancamento`; o resto usa `data_documento`. Nas compras, a
  `data_documento` é a emissão da NF do fornecedor; em metade das compras ela vem antes do lançamento, quase sempre de 1 a 8 semanas (até 147 dias).
- O saldo é por CNPJ (depósitos somados), **sem** o depósito "2 - Devolvidos (com defeito)": o saldo do
  Microvix também não o conta, então mandar uma peça para lá é saída do saldo.
- O saldo começa em zero na primeira movimentação. O estoque anterior ao Microvix entra pelo primeiro
  "Balanço do item" de cada loja (implantação, 30/06/2026; 06/07 na Matriz).

**Validação** (13/11/2026): 99,8% dos SKU x loja com saldo batem com o Microvix (8 divergências, 9 peças
em 5.764). As que sobram são reservas B2C em aberto (o Microvix desconta, a reconstrução não), um lançamento
compensado entre Bangu e Méier e casos isolados da Matriz. Os ~277 SKU x loja com saldo negativo hoje são
negativos também no Microvix. Os negativos temporários vêm de vendas sem estoque no sistema, corrigidas pelo
balanço de 09/09. Há transferências enviadas há mais de 7 dias sem entrada no destino (quase todas para a
Matriz), listadas na aba "Transferências sem par". Se a acurácia cair abaixo de 95%, o script para antes do
ciclo de vida (código de saída 3, ALERTA no pipeline; `--forcar` ignora).

**Ciclo de vida.** Modelo = referência. Escopo padrão: coleção atual. Cobertura = saldo / venda média diária
dos últimos 30 dias (faixas do `gold.py`: baixa < 20, adequada 20–45, excesso > 45). Classificação, na
ordem: `novo` (menos de 7 dias e sem venda) · `sem_venda` · `parado` (saldo > 0 e sem venda há mais de
**30 dias**) · `esgotou_rapido` (esgotou em até **30 dias** da primeira entrada) · `lento` (cobertura > 45) ·
`saudavel`. Os dois limites de 30 dias acompanham a janela da venda média: um item que esgota antes de 30
dias vendeu mais rápido que a cobertura ideal (~40 dias), e um item sem venda há 30 dias tem a venda média
zerada (a cobertura fica infinita). No consolidado, transferência entre lojas não conta como entrada. Quando
a primeira entrada é a implantação ou um ajuste, `entrada_na_implantacao` = Sim: a data real de compra é
desconhecida e idade/tempo parado são um mínimo.

**Pontos em aberto:** `LinxNaturezaOperacao` (campo `baixar_estoque`) e `LinxProdutosInventario` não são
extraídas. Hoje não existe `N` nem `C` nos dados, então o `baixar_estoque` não muda nada. Como inventário, a
validação usa os balanços do próprio Microvix (aba "Balanços").

## Proposta de transferência entre lojas

Pedido T1 v3.1. A cada rodada, dois relatórios separados: **Loja → Loja** (onde há peça sobrando numa loja de
baixo no ranking e falta numa de cima) e **Matriz → Lojas** (onde a Matriz tem a peça e a loja que vende o SKU
está zerada), com quantas peças mover. A proposta é para aprovação (Miguel e Diretora de Estilo); o lançamento
no Microvix fica com a operação.

```bash
python proposta_transferencia.py                        # Excel + 2 PDFs
python proposta_transferencia.py --sem-pdf              # só o Excel
python proposta_transferencia.py --matriz-estoque-real  # Matriz → Lojas sem considerar o Loja → Loja
run_pipeline.bat --so transferencias
python -m unittest tests.test_transferencias -v
```

Saída em `data/gold/transferencias/` (com data; no mesmo dia sobrescreve; a limpeza guarda os últimos 7 dias):

| Arquivo | Para quem | Conteúdo |
|---|---|---|
| `proposta_transferencia_AAAA-MM-DD.xlsx` | Miguel / operação | Os dois relatórios, separados por aba: Lojas · Resumo / Proposta / Separação por origem; Matriz · Resumo / Proposta / Separação por destino; Dados ruins; Notas (regras, critérios de aceite, reconciliação e parâmetros) |
| `transferencia_lojas_AAAA-MM-DD.pdf` | gestão / operação | Loja → Loja: Resumo, Proposta por SKU e separação, uma loja de origem por página |
| `transferencia_matriz_AAAA-MM-DD.pdf` | gestão / operação | Matriz → Lojas: Resumo, Proposta por SKU e separação na Matriz, uma loja de destino por página |

Código de saída: `0` ok, `1` erro, `3` alerta: algum critério de aceite automático falhou ou o PDF não pôde ser
gerado (o Excel é gravado mesmo assim; ver a aba Notas). No log aparecem a contagem dos critérios e só os
que deram FALHA; `--detalhe` lista todos.

**Regras** (Anexo T1 v3.1; limites em `transferencias.yaml`). Não se usa Cobertura em nenhuma regra nem coluna.

- **Nível de cálculo:** SKU (referência x cor x tamanho). **O** = peças do SKU na origem, **D** = no destino, as
  duas com as peças em trânsito (transferência enviada há até 7 dias sem entrada; mais antiga vai para Dados
  ruins e o SKU sai da proposta nas duas pontas).
- **Ranking de lojas:** lojas físicas por peças vendidas em 30 dias, todas as coleções (Matriz fora).
  **Ranking de produtos:** só ordena as linhas (produto mais vendido primeiro, depois o destino pelo ranking).
- **Comuns (C1 a C3):** só recebe a loja física que vendeu o SKU nos 30 dias; o destino nunca passa do **Teto de
  venda** (o que vendeu do SKU em 30 dias, mínimo 1); ficam de fora referência nova (1ª entrada há menos de 7
  dias), saldo negativo, transferência sem par e o destino que enviou a referência nos últimos 30 dias.
- **Loja → Loja:** cede a loja mais baixa no ranking que o destino, quando O − D ≥ 2; move metade da diferença,
  para baixo, limitado pelo Teto e pelo saldo físico. Destinos do topo para baixo; entre várias origens, a de
  maior O − D (empate: a mais baixa no ranking), recalculando a cada movimento. Loja que cedeu o SKU na rodada não
  recebe o mesmo SKU; loja que recebeu a referência há menos de 14 dias não cede; a origem nunca fica com 0.
- **Matriz → Lojas:** recebe a loja que vendeu o SKU e tem D = 0, até o Teto; a Matriz cede todo o saldo
  transferível; faltando peça, atende pelo ranking de lojas. Por padrão o cálculo parte do estoque já com o
  Loja → Loja (`matriz_sobre_estoque_real` no yaml ou `--matriz-estoque-real` para usar só o estoque real).
- **Critérios de aceite** (aba Notas, a cada rodada): somas Resumo = Proposta = Separação, nenhuma origem
  negativa, nenhuma linha com O − D < 2 ou no sentido proibido, Teto respeitado somando os dois relatórios,
  estoque igual ao `fato_estoque`, nenhuma coluna de Cobertura, faixa de sanidade de cada relatório e a
  reconciliação por loja da seção 5 (estoque = Microvix + trânsito; vendas = pipeline; diferença por dia a mais
  de venda em relação à base do pedido). O teste de mesa (10 linhas com o `conferir_referencia.py`) é manual.

## Tabelas de referência (`ref/`)

- `lojas.csv`: código e nome de cada loja por CNPJ.
- `categorias.csv`: de-para de setor/linha para categoria/subcategoria.
- `tamanhos.csv`: padronização, grupo e ordem dos tamanhos.
- `cores.csv`: de-para da cor do cadastro para a família de cor (usado no dashboard).
- `precos_originais.csv`: preço original (cheio) por referência, corrigido à mão (`referencia`, `preco_original`,
  `origem`, `atualizado_em`). No Microvix muitas peças antigas já entraram com preço remarcado, então o maior
  preço registrado lá não é o original. O `transform.py` leva isso para `dim_produto.preco_original`: usa o
  preço deste arquivo e, se a referência não estiver aqui, o maior preço de tabela das vendas e entradas de compra
  no Microvix (desde 30/06/2026). A coluna `fonte_preco_original` diz de onde veio (`Corrigido` ou `Microvix`).
  Desconto de uma peça = `1 − fato_estoque.preco_venda ÷ dim_produto.preco_original`. Referência repetida no
  arquivo faz o `transform.py` parar com erro; referência que não existe no cadastro aparece nas pendências.
- `colecoes_corrigidas.csv`: coleção corrigida à mão por referência (`referencia`, `colecao`, `motivo`,
  `atualizado_em`), enquanto o cadastro do Microvix não é acertado. O `transform.py` aplica a correção em
  `dim_produto.colecao` e `dim_produto.id_colecao` (o id da coleção de destino no Microvix), guarda o valor original
  em `colecao_microvix` e marca `fonte_colecao` (`Corrigido` ou `Microvix`). Todos os leitores do `id_colecao`
  (detecção da coleção atual no `gold.py`, ciclo de vida, dashboard e ad hoc) usam o da `dim_produto`. Referência
  repetida ou coleção de destino que não existe no Microvix faz o `transform.py` parar com erro. Quando o Microvix for
  corrigido, a pendência "correção de coleção já igual ao Microvix" avisa que a linha pode sair do arquivo.
- `ModeloImportacaoCliente.xlsx`: modelo de importação de clientes do Microvix.
- `crm_ajustes.csv`: ajustes manuais do CRM por cliente (`cod_cliente`, `tipo`, `observacao`). `tipo`:
  `funcionaria` e `coringa` tiram a cliente do CRM; `revendedora` põe no segmento Revendedora; `nao_revendedora`
  desfaz a marca de atacado do Alterdata (quando ligada no `crm.yaml`). Tipo desconhecido faz o `crm_clientes.py` parar.
- `crm_optout.csv`: clientes que pediram para não receber mensagens (`cod_cliente`, `data`, `observacao`). Saem de
  todos os segmentos e listas na rodada seguinte.
- `crm_carteira.csv`: passa a cliente à mão para outra vendedora (`cod_cliente`, `cod_vendedor`, `observacao`).
  Vale só para vendedora que pode ter carteira; linha que não vale é ignorada com aviso.

## Arquivos de entrada manuais (`data/raw/import/`)

Extrações do sistema antigo (Alterdata) que não vêm da API e são colocadas à mão nesta pasta (não versionada):

| Arquivo | Usado por | Para quê |
|---|---|---|
| `extracao_vendas.xlsx` | `comparativo_diario.py` | Vendas do ano anterior enquanto a `fato_vendas` não cobre o mês (antes de jul/2027). Outro caminho: `--legado`. |
| `extracao_filial.xlsx` | `comparativo_diario.py` | Cadastro de filiais: liga a filial do Alterdata à loja pelo CNPJ, para o comparativo por loja. Outro caminho: `--filiais`. |
| `extracao_clientes.xlsx` (ou `.xls`/`.csv`) | `verificar_clientes.py`, `exportar_contatos_nube.py`, `crm_clientes.py` | Cadastro de clientes legado: no `verificar_clientes.py`, a base comparada com o Microvix; no `exportar_contatos_nube.py`, o e-mail reserva, a loja e a última compra (este aceita `.xlsx` ou `.csv`); no `crm_clientes.py`, a última compra e a marca de atacado. |
| `extracao_vendedores.xlsx` | `crm_clientes.py` | Cadastro de vendedoras/funcionárias do Alterdata: o CPF (`VEN_CPF`) marca as funcionárias, que ficam fora do CRM. |

O `importar_clientes.py` não lê desta pasta: usa o `data/import/verificacao/nao_encontrados.csv` gerado pelo
`verificar_clientes.py` e o modelo `ref/ModeloImportacaoCliente.xlsx`, e grava em `data/import/microvix/`.

## Análises ad hoc (`adhoc/`)

Perguntas pontuais do negócio, fora do pipeline: só leem `data/curated` e `data/gold` (por views DuckDB em
`adhoc/analise.duckdb`, conexão só leitura) e nunca gravam nessas pastas. Cada análise é um notebook ou script
`AAAA-MM-DD_assunto` e as entregas vão para `adhoc/saidas/` (não versionada). Pergunta que se repete vira
relatório no pipeline.

```bash
python adhoc/setup.py      # recria adhoc/analise.duckdb a partir do setup_views.sql
```

Detalhes, views disponíveis e convenções em [`adhoc/README.md`](adhoc/README.md).

## Como rodar

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
copy config.example.yaml config.yaml    # depois preencha a chave e os CNPJs
```

### Rotina de atualização (`run_pipeline`)

```bash
run_pipeline.bat                       # rotina completa
run_pipeline.bat --a-partir transform  # retoma a partir de uma etapa
run_pipeline.bat --so gold pdf         # só as etapas indicadas
run_pipeline.bat --sem-pdf             # sem PDFs (o Excel sai normalmente)
run_pipeline.bat --colecao "VERAO 26"  # força a coleção no gold e no estoque
run_pipeline.bat --detalhe             # etapas com as tabelas de diagnóstico
run_pipeline.bat --dry-run             # mostra o que rodaria e confere os pré-requisitos, sem rodar
```

No Linux, use `./run_pipeline.sh` com os mesmos argumentos (ex.: `./run_pipeline.sh --so comparativo pdf`).

| Etapa | Script | Depende de |
|---|---|---|
| `extract` (crítica) | `extract.py tudo` | — |
| `transform` (crítica) | `transform.py` | extract |
| `gold` | `gold.py` | transform |
| `estoque_colecao` | `estoque_loja_colecao.py` | transform |
| `relatorio` | `relatorio_excel.py` | transform |
| `estoque` | `estoque_historico.py` | transform |
| `transferencias` | `proposta_transferencia.py` | transform, estoque (usa a `fato_movimento_estoque`) |
| `comparativo` | `comparativo_diario.py` | transform |
| `vendedoras` | `performance_vendedoras.py` | transform |
| `pdf` | `pdf_relatorios.py` | gold |
| `limpeza` | `limpar_saidas.py` | — (roda sempre, mesmo depois de uma falha) |

- **Status de cada etapa:** `OK` · `ALERTA` (terminou com ressalva, código 3: PDF não gerado, acurácia do
  estoque baixa, critério de aceite das transferências) · `FALHA` · `PULADA` (uma dependência não teve sucesso,
  ou o pipeline foi interrompido). Falha em etapa crítica interrompe o resto (a limpeza ainda roda). Com `--so`,
  dependências fora da lista contam como atendidas.
- **Pré-requisitos**, conferidos antes de começar: bibliotecas do `requirements.txt`, `config.yaml` com a chave
  (se tiver `extract`), `data/curated` (se pular o `transform`) e LibreOffice. Sem LibreOffice os PDFs são
  desligados sozinhos e as etapas que os geram terminam em `ALERTA`, com o Excel gravado.
- **Tempo máximo** por etapa (60 min no extract, 30 nas demais): passou disso, a etapa é encerrada como `FALHA`.
- **Trava:** `data/pipeline.lock` (PID e hora) impede duas execuções juntas; lock de processo que já morreu é
  liberado sozinho.
- **Logs:** `logs/pipeline_AAAAMMDD_HHMMSS.log` é o enxuto: o que cada etapa gravou, avisos, a última linha do
  erro e uma tabela de resumo no fim. `logs/detalhe/pipeline_..._detalhe.log` tem a saída completa (com
  tracebacks). As etapas só imprimem as tabelas de diagnóstico com `--detalhe`.
- **Código de saída:** `0` ok · `1` alguma etapa falhou · `2` já estava rodando · `3` concluído com alertas.
  Se der `PermissionError`, quase sempre é uma planilha ou PDF de saída aberto.
- **Testes:** `python -m unittest tests.test_run_pipeline -v` (orquestração, dependências, logs e trava);
  `python -m unittest discover -s tests -v` roda todos os testes do projeto.

Exemplo do fim do log:

```
Resumo:
  extract         OK          8s
  transform       OK          0s
  ...
  comparativo     OK          1s  1 aviso(s)
  pdf             OK          2s
  limpeza         OK          0s
Resultado: CONCLUÍDO em 0.6 min · log: logs/pipeline_20261207_142058.log
```

### Limpeza das saídas com data

As saídas com data no nome (`<nome>_AAAA-MM-DD.xlsx/.pdf`) se acumulam a cada rodada. A etapa `limpeza`
(`limpar_saidas.py`) deixa em cada pasta de `data/gold/<relatório>/`, por tipo de arquivo:

- sempre o **mais recente** (se o pipeline parar, o último relatório não some);
- os dos **últimos 3 dias** (7 nas transferências);
- no comparativo diário, o **último de cada mês fechado**;
- tipos que não aparecem há mais de 30 dias (nomes antigos) saem por inteiro.

Arquivos de nome fixo, subpastas (`parquet/`) e tudo fora de `data/gold` nunca são tocados. Também apaga os
logs com mais de 30 dias (detalhe: 7). As regras ficam em `retencao.yaml`. Arquivo aberto no Excel não é
apagado e a etapa termina em `ALERTA`.

```bash
python limpar_saidas.py --simular      # mostra o que apagaria
python limpar_saidas.py                # apaga
python -m unittest tests.test_retencao -v
```

### PDF dos relatórios

Gera, na pasta de cada relatório:

- `data/gold/ranking_produtos/ranking_produtos_AAAA-MM-DD.pdf`: aba `Ranking` do `01_ranking_produtos.xlsx` (top 20 do mês);
- `data/gold/ranking_produtos/ranking_produtos_lojas_AAAA-MM-DD.pdf`: aba `Ranking por loja` do `01_ranking_produtos_lojas.xlsx` (top 20 do mês de cada loja, uma loja por página; opção `quebra_pagina_por` do `relatorios_pdf.yaml`);
- `data/gold/cobertura/cobertura_estoque_AAAA-MM-DD.pdf`: aba `Cobertura` do `02_cobertura.xlsx`;
- `data/gold/estoque_loja_colecao/estoque_loja_colecao_AAAA-MM-DD.pdf`: só a aba `Por loja` do `06_estoque_loja_colecao.xlsx` (blocos por loja com o total da loja e o total da rede).

Todos em A4 paisagem, com cabeçalho da tabela e nota/legenda repetidos em toda página,
bordas finas e "Página X de Y". Rodar de novo no mesmo dia sobrescreve. O XLSX original não é alterado:
o layout é aplicado numa cópia temporária.

- **Pré-requisito:** LibreOffice instalado. O script procura o `soffice.exe` na chave `soffice` do
  `config.yaml` (opcional), depois no `PATH` e em `C:\Program Files\LibreOffice\program\`.
- **Ligar/desligar:** `ativo` em `relatorios_pdf.yaml` (versionado; hoje ligado). Larguras de
  coluna, filtros (cobertura: só estoque atual > 0), bordas e título ficam no mesmo arquivo, um bloco por
  relatório (cada um com seu `ativo`).
- **Rodar:** a etapa `pdf` roda depois do `gold` e do `estoque_colecao` no pipeline (depende só do `gold`: se o `estoque_colecao` falhar, o PDF dele sai do último Excel gravado, com a data da posição na nota). Avulso:

```bash
run_pipeline.bat --so pdf              # depois de o gold já ter rodado
python pdf_relatorios.py --so ranking
python pdf_relatorios.py --so cobertura
```

Sem LibreOffice, o pipeline desliga os PDFs e a etapa fica em `ALERTA`; PDF aberto num leitor faz a etapa
falhar. Os Excel continuam intactos nos dois casos. Testes: `python -m unittest tests.test_pdf -v`.

### Agendamento (Agendador de Tarefas do Windows)

```powershell
powershell -ExecutionPolicy Bypass -File .\agendar_tarefa.ps1                 # todo dia às 06:00
powershell -ExecutionPolicy Bypass -File .\agendar_tarefa.ps1 -Horario 05:30
powershell -ExecutionPolicy Bypass -File .\agendar_tarefa.ps1 -Remover
```

Cria a tarefa "Karamello Pipeline", que roda `run_pipeline.bat` com o seu usuário quando ele está logado.
Se o PC estiver desligado no horário, ela roda assim que possível. Para conferir, use
`Get-ScheduledTaskInfo -TaskName 'Karamello Pipeline'` (`LastTaskResult`: 0 = sucesso, 3 = com alertas,
1 = alguma etapa falhou, 2 = já estava rodando) e o log mais recente em `logs/`.

### Agendamento no Linux (cron)

```bash
./agendar_tarefa.sh                    # todo dia às 06:00
./agendar_tarefa.sh --horario 05:30
./agendar_tarefa.sh --mostrar          # mostra a linha agendada
./agendar_tarefa.sh --remover
```

Põe no crontab do seu usuário (sem sudo) uma linha marcada com `# karamello-pipeline` que roda
`run_pipeline.sh`; rodar de novo troca o horário sem duplicar, e as outras linhas do crontab ficam como estão.
A saída do console da última rodada fica em `logs/cron_ultima_rodada.log`, e os logs normais em `logs/`.
Diferente do Windows, o cron **não** roda depois se o PC estava desligado no horário: nesse caso, rode
`./run_pipeline.sh` à mão. Se duas rodadas se encontrarem, a trava do pipeline faz a segunda sair com código 2.

## Dados e segredos

`config.yaml` (tem a chave da API), `data/` e `logs/` **não são versionados**, porque têm dados de
clientes e arquivos gerados. Use `config.example.yaml` como modelo.
