# Karamello Data

Pipeline de dados da rede de lojas Karamello. Extrai vendas, produtos e estoque do ERP **Linx Microvix**
(WebApi de Saída Padrão), organiza tudo em camadas Parquet e gera relatórios em Excel para a gestão de
estoque e de vendas. Também tem scripts de apoio para migrar o cadastro de clientes legado para o Microvix.

## Fluxo

```
Microvix (API)  ──extract.py──▶  data/raw       (Parquet bruto, incremental por timestamp)
                                    │
                           transform.py
                                    ▼
                                 data/curated   (fato_vendas, fato_estoque, dim_produto, dim_loja)
                                    │
                    ┌───────────────┴───────────────┐
                 gold.py                    relatorio_excel.py
                    ▼                               ▼
              data/gold/*.xlsx            saidas/relatorio_karamello_AAAA-MM-DD.xlsx
       (gestão de estoque da coleção)          (relatório de vendas para o negócio)
```

## Scripts

| Script | O que faz |
|---|---|
| `run_pipeline.py` | Orquestra a rotina completa (extract → transform → gold → relatório) com log, trava e código de saída. `run_pipeline.bat` é o ponto de entrada do Agendador e `agendar_tarefa.ps1` registra a tarefa. |
| `client.py` | Cliente mínimo da WebApi Microvix: monta o XML, faz a chamada e converte o retorno em DataFrame. |
| `extract.py` | Extração para a camada raw. Etapas: `lojas`, `produtos`, `movimento`, `estoque` ou `tudo`. A primeira carga de movimento vai mês a mês; depois é incremental pelo `timestamp`, guardado em `data/state.json`. |
| `transform.py` | Monta a camada curated com DuckDB: dedup pela versão mais recente, regras de venda/devolução, de-paras de `ref/` e checagens (vendas por mês e por loja, pendências de cadastro). |
| `gold.py` | Relatórios de estoque da coleção atual: ranking mensal de produtos (top 20), cobertura, vendas por tamanho/linha, ameaças de ruptura e valor médio. |
| `relatorio_excel.py` | Relatório Excel formatado de vendas para o negócio. |
| `pdf_relatorios.py` | PDF opcional dos relatórios de ranking e de cobertura para imprimir e mandar por WhatsApp (LibreOffice headless). Desligado por padrão; ver [PDF dos relatórios](#pdf-dos-relatórios-opcional). |
| `estoque_historico.py` | Histórico de estoque: livro-razão de movimentações, saldo diário reconstruído, validação contra o Microvix e ciclo de vida dos produtos. Lógica em `estoque/`, regras e limiares em `estoque/config.py`. Detalhes na seção [Histórico de estoque e ciclo de vida](#histórico-de-estoque-e-ciclo-de-vida). |
| `proposta_transferencia.py` | Proposta de transferência (pedido T1 v3.1): Loja → Loja e Matriz → Lojas, em um Excel e dois PDFs. Lógica em `transferencias/`, parâmetros em `transferencias.yaml`. Detalhes na seção [Proposta de transferência entre lojas](#proposta-de-transferência-entre-lojas). |
| `comparativo_diario.py` | Vendas dia a dia do mês atual x mesmo mês do ano anterior (valor, peças, acumulado e variação), com dados **até o dia anterior**, em `saidas/comparativo_diario_AAAA-MM_AAAA-MM-DD.xlsx` e `.pdf` (A4 paisagem, uma página; PDF pelo LibreOffice, como o `pdf_relatorios.py`). Roda todo dia como etapa `comparativo` do pipeline (`run_pipeline.bat --so comparativo`). O ano anterior vem da `fato_vendas` quando ela cobre o mês; antes de jul/2027, da extração de vendas do Alterdata (`data/raw/import/extracao_vendas.xlsx`, colunas `VEN_*`: natureza 41 soma e 21 (devolução) subtrai, valor = `VEN_LIQUIDO`, sem a filial 05 Atacado e sem lançamentos de acerto com valor por peça acima de 3x o preço de tabela; a primeira leitura grava um cache em `data/curated/alterdata_extracao_vendas.parquet`, refeito quando o xlsx muda). Uso: `python comparativo_diario.py [--mes 2026-12] [--ate AAAA-MM-DD] [--legado arquivo.xlsx] [--sem-pdf]`. Testes: `python -m unittest tests.test_comparativo_diario -v`. |
| `dashboards/` | Dashboard de performance de produto (Streamlit): produtos, tamanhos, categorias e cores. Abrir com `dashboardsbrir_dashboard.bat`. Detalhes em `dashboards/README.md`. |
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
python -m unittest discover -s tests -v           # testes das regras (dados sintéticos)
```

Também roda como etapa `estoque` do `run_pipeline.py` (`run_pipeline.bat --so estoque`). Reprocessa tudo a
cada execução (leva uns 20 segundos).

| Saída | O que é |
|---|---|
| `data/curated/fato_movimento_estoque.parquet` | Livro-razão: um item movimentado por linha, com `categoria_movimento` e `quantidade_com_sinal` |
| `data/curated/fato_saldo_diario.parquet` | Dia x CNPJ x SKU: saldo de abertura e fechamento, entradas, saídas, vendas brutas/líquidas, devoluções, trocas, compras, transferências e ajustes |
| `data/gold/validacao_saldo_estoque.xlsx` | Saldo reconstruído x saldo do Microvix, hipóteses das divergências, saldos negativos, transferências sem par, balanços, vendas x `fato_vendas` |
| `data/gold/ciclo_vida_produto.xlsx` | Modelo (referência) consolidado, com abas de dicionário e parâmetros |
| `data/gold/ciclo_vida_produto_loja.xlsx` / `ciclo_vida_sku.xlsx` | Modelo x loja / SKU x loja |
| `data/gold/evolucao_estoque_semanal.xlsx` (e `_loja`) | Curva de vida: modelo x semana com saldo médio, entradas, vendas líquidas e cobertura |
| `data/gold/dicionario_ciclo_vida.xlsx` | Definição de cada coluna |
| `data/gold/parquet/*.parquet` | As mesmas tabelas em Parquet, para o Power BI |

As planilhas novas têm o cabeçalho na linha 1 (sem título acima), para o Power BI ler sem ajuste.

**Regras do livro-razão** (todas em `estoque/config.py`):

- Saem cancelados e excluídos (estado atual do registro, depois do upsert pelo `timestamp`).
- Sinal: `E` +, `S` −, `DE` −, `DS` +. `N` (neutro) só mexe no saldo se a natureza tiver `baixar_estoque`;
  `C` (nota substitutiva) é ignorada. Reserva (`tipo_transacao` R) não mexe no saldo.
- Categorias: venda, devolucao_cliente, troca_cliente, compra, transferencia_entrada/saida,
  transferencia_deposito, ajuste, devolucao_fornecedor, reserva, nota_substitutiva, neutro, outros.
- **Vendas líquidas = vendas − devoluções (DS)**. Trocas (entrada com natureza TROCA NACIONAL) somam no saldo
  mas **não** abatem das vendas, como nos relatórios atuais. A validação confere que as vendas líquidas do
  livro-razão batem peça a peça com a `fato_vendas`.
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
ciclo de vida (código de saída 3; `--forcar` ignora).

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

Saída em `data/gold/transferencias/` (com data, para guardar o histórico das rodadas; no mesmo dia sobrescreve):

| Arquivo | Para quem | Conteúdo |
|---|---|---|
| `proposta_transferencia_AAAA-MM-DD.xlsx` | Miguel / operação | Os dois relatórios, separados por aba: Lojas · Resumo / Proposta / Separação por origem; Matriz · Resumo / Proposta / Separação por destino; Dados ruins; Notas (regras, critérios de aceite, reconciliação e parâmetros) |
| `transferencia_lojas_AAAA-MM-DD.pdf` | gestão / operação | Loja → Loja: Resumo, Proposta por SKU e separação, uma loja de origem por página |
| `transferencia_matriz_AAAA-MM-DD.pdf` | gestão / operação | Matriz → Lojas: Resumo, Proposta por SKU e separação na Matriz, uma loja de destino por página |

Código de saída: `0` ok, `1` erro, `3` algum critério de aceite automático falhou (os arquivos são gravados
mesmo assim; ver a aba Notas).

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

## Como rodar

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
copy config.example.yaml config.yaml    # depois preencha a chave e os CNPJs
```

Rotina de atualização (tudo de uma vez, com log em `logs/`):

```bash
run_pipeline.bat                       # extract tudo -> transform -> gold -> relatorio -> estoque -> transferencias -> comparativo -> pdf
run_pipeline.bat --a-partir transform  # retoma a partir de uma etapa
run_pipeline.bat --so gold             # roda só uma etapa
```

O `run_pipeline.py` interrompe tudo se `extract` ou `transform` falhar. `gold` e `relatorio` rodam
independentes uns dos outros (`estoque` e `pdf` também). Uma trava (`data/pipeline.lock`) impede duas execuções ao mesmo tempo, e logs
com mais de 30 dias são apagados. Código de saída: `0` ok, `1` alguma etapa falhou, `2` já estava rodando.
Se der `PermissionError`, quase sempre é uma planilha de saída aberta no Excel.

### PDF dos relatórios (opcional)

Gera, em `data/gold/pdf/`:

- `ranking_produtos_AAAA-MM-DD.pdf`: aba `Ranking` de `data/gold/01_ranking_produtos.xlsx` (top 20 do mês);
- `cobertura_estoque_AAAA-MM-DD.pdf`: aba `Cobertura` de `data/gold/02_cobertura.xlsx`.

Todos em A4 paisagem, com cabeçalho da tabela e nota/legenda repetidos em toda página,
bordas finas e "Página X de Y". Rodar de novo no mesmo dia sobrescreve. O XLSX original não é alterado:
o layout é aplicado numa cópia temporária.

- **Pré-requisito:** LibreOffice instalado. O script procura o `soffice.exe` na chave `soffice` do
  `config.yaml` (opcional), depois no `PATH` e em `C:\Program Files\LibreOffice\program\`.
- **Ligar:** em `relatorios_pdf.yaml` (versionado), troque `ativo: false` por `ativo: true`. Larguras de
  coluna, filtros (cobertura: só estoque atual > 0), bordas e título ficam no mesmo arquivo, um bloco por
  relatório (cada um com seu `ativo`).
- **Rodar:** a etapa `pdf` roda no fim do pipeline (desligada, termina sem fazer nada). Avulso:

```bash
run_pipeline.bat --so pdf              # depois de o gold já ter rodado
python pdf_relatorios.py --so ranking
python pdf_relatorios.py --so cobertura
```

Se a etapa falhar (LibreOffice ausente, PDF aberto num leitor), o pipeline termina "com falhas", mas os
Excel continuam intactos. Testes: `python -m unittest tests.test_pdf -v`.

### Agendamento (Agendador de Tarefas do Windows)

```powershell
powershell -ExecutionPolicy Bypass -File .\agendar_tarefa.ps1                 # todo dia às 06:00
powershell -ExecutionPolicy Bypass -File .\agendar_tarefa.ps1 -Horario 05:30
powershell -ExecutionPolicy Bypass -File .\agendar_tarefa.ps1 -Remover
```

Cria a tarefa "Karamello Pipeline", que roda `run_pipeline.bat` com o seu usuário quando ele está logado.
Se o PC estiver desligado no horário, ela roda assim que possível. Para conferir, use
`Get-ScheduledTaskInfo -TaskName 'Karamello Pipeline'` (`LastTaskResult` 0 = sucesso) e o log mais recente em `logs/`.

## Dados e segredos

`config.yaml` (tem a chave da API), `data/` e `saidas/` **não são versionados**, porque têm dados de
clientes e arquivos gerados. Use `config.example.yaml` como modelo.
