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
| `client.py` | Cliente mínimo da WebApi Microvix: monta o XML, faz a chamada e converte o retorno em DataFrame. |
| `extract.py` | Extração para a camada raw. Etapas: `lojas`, `produtos`, `movimento`, `estoque` ou `tudo`. A primeira carga de movimento vai mês a mês; depois é incremental pelo `timestamp`, guardado em `data/state.json`. |
| `transform.py` | Monta a camada curated com DuckDB: dedup pela versão mais recente, regras de venda/devolução, de-paras de `ref/` e checagens (vendas por mês e por loja, pendências de cadastro). |
| `gold.py` | Relatórios de estoque da coleção atual: ranking de produtos, cobertura, vendas por tamanho/linha, ameaças de ruptura e valor médio. |
| `relatorio_excel.py` | Relatório Excel formatado de vendas para o negócio. |
| `check.py` | Conferência rápida da camada raw (usada para validar as regras de venda). |
| `conferir_referencia.py` | Diagnóstico de estoque de uma referência por variação e loja. Uso: `python conferir_referencia.py 012127` |
| `verificar_clientes.py` | Compara a base de clientes legada com o cadastro do Microvix (`--atualizar` baixa o cadastro de novo). |
| `importar_clientes.py` | Converte os clientes não encontrados para a planilha de importação do Microvix (gera um lote de teste com 10 clientes). |

## Regras de negócio principais

- **Venda** = operação `S` com `tipo_transacao` vazio, `S` ou `V`. **Devolução** = operação `DS`, que entra com valor negativo.
  Ficam de fora transferências, ajustes, reservas e documentos cancelados ou excluídos.
- **Cobertura (dias)** = estoque atual ÷ venda média diária dos últimos 30 dias.
  Baixa: menos de 20 dias · Adequada: de 20 a 45 · Excesso: mais de 45.
- **Ameaça de ruptura** = referência + tamanho com cobertura abaixo de 20 dias, por loja e no consolidado.
- **Coleção atual** = maior `id_colecao` entre as coleções que venderam nos últimos 30 dias (dá para forçar com `--colecao`).

## Tabelas de referência (`ref/`)

- `lojas.csv`: código e nome de cada loja por CNPJ.
- `categorias.csv`: de-para de setor/linha para categoria/subcategoria.
- `tamanhos.csv`: padronização, grupo e ordem dos tamanhos.
- `ModeloImportacaoCliente.xlsx`: modelo de importação de clientes do Microvix.

## Como rodar

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
copy config.example.yaml config.yaml    # depois preencha a chave e os CNPJs
```

Rotina de atualização:

```bash
python extract.py tudo
python transform.py
python gold.py
python relatorio_excel.py
```

## Dados e segredos

`config.yaml` (tem a chave da API), `data/` e `saidas/` **não são versionados**, porque têm dados de
clientes e arquivos gerados. Use `config.example.yaml` como modelo.
