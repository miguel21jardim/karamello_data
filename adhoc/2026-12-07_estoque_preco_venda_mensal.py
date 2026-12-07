"""Gera e executa o notebook com o valor do estoque a preço de venda, por loja, mês a mês.

Pergunta (07/12/2026): valor do estoque a preço de venda de cada loja, mês a mês.

Regras:
- Saldo: data/curated/fato_saldo_diario.parquet (saldo reconstruído pelo estoque_historico.py a partir do
  LinxMovimento). Posição de cada mês = saldo de fechamento do último dia do mês; no mês corrente, do último
  dia com dado. Se um SKU não tiver linha nesse dia, vale a última linha anterior.
- SKUs com saldo negativo contam como zero (como o gold.py e o ciclo de vida fazem).
- Preço de venda: o ATUAL do Microvix (fato_estoque.preco_venda; sem ele, dim_produto.preco_original).
  O Microvix não guarda histórico de preço, então os meses passados são valorizados ao preço de hoje.
- Todas as lojas, Matriz incluída, com total geral e total sem a Matriz.

Saídas:
    adhoc/2026-12-07_estoque_preco_venda_mensal.ipynb                  (notebook executado)
    adhoc/saidas/2026-12-07_estoque_preco_venda_mensal.xlsx           (a tabela loja x mês, pelo exportar_excel)

Uso:
    python adhoc/2026-12-07_estoque_preco_venda_mensal.py [--sem-executar]
"""
import argparse
from pathlib import Path

import nbformat
from nbconvert.preprocessors import ExecutePreprocessor
from nbformat.v4 import new_code_cell, new_markdown_cell, new_notebook

ADHOC = Path(__file__).resolve().parent
NOTEBOOK = ADHOC / f"{Path(__file__).stem}.ipynb"

CELULAS = [
    ("md", """# Valor do estoque a preço de venda, por loja, mês a mês

Pergunta (07/12/2026): valor do estoque a preço de venda de cada loja, mês a mês.

- **Saldo:** `fato_saldo_diario` (reconstruído do LinxMovimento pelo `estoque_historico.py`). Posição do mês =
  saldo de fechamento do último dia do mês; no mês corrente, do último dia com dado.
- **Negativos:** SKU com saldo negativo conta como zero.
- **Preço:** preço de venda **atual** (`fato_estoque.preco_venda`, ou `dim_produto.preco_original` se faltar).
  O Microvix não guarda histórico de preço, então os meses passados estão valorizados ao preço de hoje.
- O histórico começa em 30/06/2026 (primeiro dia reconstruído), por isso junho mostra só a posição de abertura.

Gerado por `adhoc/2026-12-07_estoque_preco_venda_mensal.py`."""),
    ("code", """import sys
from pathlib import Path

import duckdb
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import pandas as pd

ADHOC = Path.cwd() if (Path.cwd() / "utils.py").exists() else Path.cwd() / "adhoc"
sys.path.insert(0, str(ADHOC))
from utils import RAIZ, exportar_excel

CURATED = (RAIZ / "data" / "curated").as_posix()
pd.set_option("display.float_format", lambda v: f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))
con = duckdb.connect()"""),
    ("code", """# posição de fechamento de cada mês por loja x SKU, valorizada ao preço de venda atual
posicao = con.sql(f\"\"\"
with saldo as (
    select cnpj, cod_produto, data::date as data, saldo_fechamento
    from read_parquet('{CURATED}/fato_saldo_diario.parquet')
),
fechamentos as (           -- último dia de cada mês (ou último dia com dado)
    select date_trunc('month', data)::date as mes, max(data) as fechamento
    from saldo group by 1
),
ultimo as (                -- última linha de cada SKU até o fechamento do mês
    select f.mes, f.fechamento, s.cnpj, s.cod_produto,
           arg_max(s.saldo_fechamento, s.data) as saldo
    from fechamentos f
    join saldo s on s.data <= f.fechamento
    group by all
),
preco as (
    select p.cod_produto,
           coalesce(max(e.preco_venda) filter (where e.preco_venda > 0), max(p.preco_original)) as preco_venda
    from read_parquet('{CURATED}/dim_produto.parquet') p
    left join read_parquet('{CURATED}/fato_estoque.parquet') e using (cod_produto)
    group by 1
)
select u.mes, u.fechamento, l.codigo_loja, l.codigo_loja || ' - ' || l.nome_loja as loja,
       sum(greatest(u.saldo, 0))                          as pecas,
       sum(greatest(u.saldo, 0) * coalesce(p.preco_venda, 0)) as valor_preco_venda,
       sum(case when u.saldo > 0 and p.preco_venda is null then u.saldo else 0 end) as pecas_sem_preco,
       count(*) filter (where u.saldo < 0)                as skus_negativos
from ultimo u
join read_parquet('{CURATED}/dim_loja.parquet') l using (cnpj)
left join preco p using (cod_produto)
group by all
order by u.mes, l.codigo_loja
\"\"\").df()

print("Fechamentos:", ", ".join(f"{m:%m/%Y} → {f:%d/%m}" for m, f in
                                 posicao[["mes", "fechamento"]].drop_duplicates().itertuples(index=False)))
print(f"Peças sem preço: {posicao['pecas_sem_preco'].sum():,.0f}")"""),
    ("code", """# tabela loja x mês (R$ a preço de venda)
def tabela(df, coluna):
    t = df.pivot_table(index=["codigo_loja", "loja"], columns="mes", values=coluna, aggfunc="sum", fill_value=0)
    t = t.droplevel("codigo_loja")
    t.columns = [f"{m:%m/%Y}" for m in t.columns]
    matriz = t.index.str.contains("MATRIZ", case=False)
    t.loc["Total sem Matriz"] = t[~matriz].sum()
    t.loc["Total"] = t.iloc[:-1].sum()
    t.index.name = "Loja"
    return t

valor = tabela(posicao, "valor_preco_venda")
valor"""),
    ("code", """# peças em estoque no mesmo fechamento (para conferência)
pecas = tabela(posicao, "pecas")
pecas.astype(int)"""),
    ("code", """# variação mês contra mês do valor
variacao = valor.pct_change(axis=1).iloc[:, 1:]
variacao.style.format("{:+.1%}")"""),
    ("code", """lojas = valor.drop(index=["Total", "Total sem Matriz"])
fig, ax = plt.subplots(figsize=(11, 5))
for loja, linha in lojas.iterrows():
    ax.plot(linha.index, linha.values, marker="o", label=loja)
ax.yaxis.set_major_formatter(mtick.FuncFormatter(lambda v, _: f"R$ {v/1000:,.0f} mil".replace(",", ".")))
ax.set_title("Valor do estoque a preço de venda (fechamento do mês)")
ax.grid(axis="y", alpha=.3)
ax.legend(loc="center left", bbox_to_anchor=(1, .5), frameon=False)
plt.tight_layout()
plt.show()"""),
    ("code", """saida = valor.reset_index()
arq = exportar_excel(saida, "estoque_preco_venda_mensal",
                     formatos={c: 'R$ #,##0.00' for c in saida.columns if c != "Loja"})
arq"""),
]


def montar():
    nb = new_notebook()
    nb.cells = [new_markdown_cell(src) if tipo == "md" else new_code_cell(src) for tipo, src in CELULAS]
    nb.metadata["kernelspec"] = {"name": "python3", "display_name": "Python 3", "language": "python"}
    return nb


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--sem-executar", action="store_true", help="só grava o notebook, sem rodar as células")
    args = ap.parse_args()

    nb = montar()
    if not args.sem_executar:
        ExecutePreprocessor(timeout=600, kernel_name="python3").preprocess(nb, {"metadata": {"path": str(ADHOC)}})
    nbformat.write(nb, NOTEBOOK)
    print(NOTEBOOK)
