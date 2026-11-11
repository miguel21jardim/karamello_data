# Análises ad hoc

Espaço para perguntas pontuais do negócio, feitas com DuckDB + notebooks Jupyter.
Fica **separado do pipeline**: só lê `data/curated` e `data/gold`, nunca grava nessas pastas.

## Como usar

```bash
pip install -r requirements.txt     # na raiz, com a .venv ativa
python adhoc/setup.py               # recria adhoc/analise.duckdb e lista as linhas de cada view
```

O `setup.py` apaga e recria o banco a partir do `setup_views.sql`, então pode rodar quantas vezes quiser.
As views apontam para os arquivos, não copiam dados. Depois de uma nova carga do pipeline elas já mostram
os números novos, sem rodar o setup de novo. Só é preciso rodar o setup quando o `setup_views.sql` mudar.

Views disponíveis:
- **curated:** `lojas`, `produtos`, `estoque` (saldo atual por produto × loja) e `vendas`.
- **gold:** `gold_ranking_produtos`, `gold_menos_vendidos`, `gold_cobertura`, `gold_cobertura_resumo`,
  `gold_grade_linha`, `gold_grade_detalhe`, `gold_ruptura_loja`, `gold_ruptura_consolidado` e `gold_valor_medio`.
  O gold é Excel. Cada aba é lida a partir da linha 3 (o cabeçalho), então uma mudança de layout no `gold.py`
  quebra a view correspondente, e o `setup.py` acusa o erro.

No notebook:

```python
from utils import LOJAS, conectar, consulta, exportar_excel

df = consulta("select * from estoque where cnpj = ?", ["61068275000232"])
exportar_excel(df, "estoque_meier")      # -> adhoc/saidas/AAAA-MM-DD_estoque_meier.xlsx
```

## Convenções

- **Notebooks:** `AAAA-MM-DD_assunto.ipynb` (data em que a pergunta chegou), na própria pasta `adhoc/`.
- **Entregas:** os Excel vão para `adhoc/saidas/` pelo `exportar_excel`. Não são versionados.
- **Somente leitura:** a conexão do `utils.conectar()` é read-only. Se faltar um dado ou uma regra,
  o ajuste vai no pipeline (`transform.py` / `gold.py`), não aqui.
- **Promoção:** se a mesma pergunta for pedida 2 ou 3 vezes, ela deixa de ser ad hoc e vira uma tabela no
  gold (ou no dashboard), com a lógica levada para o pipeline.
