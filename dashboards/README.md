# Dashboards

Um dashboard por assunto, todos em **Streamlit** e locais: **produtos** (`app.py`, porta 8501) e **clientes/CRM** (`clientes/app.py`, porta 8502, veja a seção no fim). Os dois podem ficar abertos ao mesmo tempo.

Dashboard de performance de produto feito em **Streamlit**. Ele lê `data/curated` direto, então sempre mostra a
última carga do pipeline. Roda só no seu PC: não precisa de servidor, login nem internet.

## Como abrir

Dê dois cliques em `dashboards\abrir_dashboard.bat`. O navegador abre em `http://localhost:8501`.
A janela preta é o servidor do dashboard: deixe aberta enquanto usa e feche para encerrar.

No Linux, rode `./dashboards/abrir_dashboard.sh` (de qualquer pasta). O navegador abre no mesmo endereço;
deixe o terminal aberto enquanto usa e encerre com Ctrl+C.

Pela linha de comando, a partir da raiz do repositório, com a `.venv` ativa:

```bash
streamlit run dashboards/app.py
```

Depois que o pipeline rodar, clique em **Recarregar dados** na barra lateral (os dados ficam em cache por 10 minutos).

## Páginas

| Página | O que mostra |
|---|---|
| **Produtos** | KPIs, top 15 e ranking por referência. Ao clicar numa linha, aparece a grade cor × tamanho (vendido, estoque e sell-through). |
| **Tamanhos** | % da venda vs % do estoque por tamanho (separado por grade: letras, números…) e a grade por categoria/subcategoria. |
| **Categorias** | Treemap categoria → subcategoria, mix venda vs estoque, evolução semanal e tabela. |
| **Cores** | Ranking por família de cor ou por cor do cadastro e mapa de calor categoria/subcategoria × cor. |

Os filtros da barra lateral (coleção, período, loja, categoria e subcategoria) valem para todas as páginas.
A coleção começa na **coleção atual**, com a mesma regra do `gold.py`.

## Métricas

- **Peças vendidas / faturamento líquido:** vendas menos devoluções (mesma regra da curated).
- **% de participação:** peso do item no total da seleção.
- **Sell-through** = vendido no período ÷ (vendido no período + estoque atual). Como só existe a foto atual
  do estoque, o número é confiável quando o período cobre a coleção inteira (o padrão). Se o período começar
  depois da primeira venda, a barra lateral mostra um aviso, porque o valor fica subestimado.
- Estoque negativo (erro de lançamento) conta como zero.

## Arquivos

- `app.py`: filtros globais e navegação.
- `dados.py`: leitura da curated com DuckDB, filtros e o cálculo das métricas (`resumo`).
- `ui.py`: KPIs, tabela formatada e gráficos padrão.
- `paginas/`: uma página por arquivo. Para criar uma página nova, crie o arquivo aqui e registre em `app.py`.
- Famílias de cor: `ref/cores.csv` (de-para cor do cadastro → família). Cor nova sem de-para aparece como
  "Sem família"; basta incluir uma linha no CSV.

## Dashboard de clientes (CRM)

Fica em `clientes/` e segue a mesma estrutura do de produtos (`app.py` com filtros e navegação, `dados.py`,
`ui.py` e `paginas/`). Abra com dois cliques em `dashboards\abrir_clientes.bat` (Linux:
`./dashboards/abrir_clientes.sh`); o navegador abre em `http://localhost:8502`. Pela linha de comando:
`streamlit run dashboards/clientes/app.py --server.port 8502`.

Lê o resultado do CRM: rode antes `python crm_clientes.py` (segmentos e carteiras) e, para a página de listas,
`python crm_listas.py`. Também precisa da `fato_vendas` com `cod_cliente` (transform.py da branch do CRM).
Não carrega CPF; celular e link do WhatsApp ficam só no PDF e no Excel das listas.

| Página | O que mostra |
|---|---|
| **Visão geral** | Clientes no CRM, ativas, VIP, % das vendas com cliente identificada, % que compraram 2+ vezes; clientes por segmento e segmentos por loja. |
| **Segmentos** | Um segmento por vez: WhatsApp, valor médio, ticket, dias sem comprar, tamanhos e categorias preferidos e a lista de clientes (com busca). |
| **Identificação** | % dos cupons e do faturamento com cliente identificada, por loja e por semana. |
| **Recompra** | Clientes que compraram no período, novas, quantas compraram 2+ vezes, faturamento por frequência e novas × já clientes por mês. |
| **Carteiras** | Tamanho da carteira de cada vendedora por segmento, carteiras da loja e a lista de clientes de uma carteira. |
| **Listas da semana** | Contatos por motivo, por dia e por vendedora na semana escolhida (pastas de `data/gold/crm/listas/`). |

Filtros: período das vendas (Identificação e Recompra) e loja (nas páginas de clientes, a loja da carteira ou a
loja onde ela mais compra). Segmentos e carteiras são a foto da última rodada do `crm_clientes.py`.
