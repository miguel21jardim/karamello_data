"""Funções de apoio para as análises ad hoc (notebooks em adhoc/).

Tudo aqui é somente leitura sobre curated e gold. Uso no notebook:
    from utils import conectar, consulta, exportar_excel, LOJAS
"""
import csv
import datetime as dt
from pathlib import Path

import duckdb
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ADHOC = Path(__file__).resolve().parent
RAIZ = ADHOC.parent
BANCO = ADHOC / "analise.duckdb"
SAIDAS = ADHOC / "saidas"

# ---------- estilo (o mesmo do relatorio_excel.py) ----------
FONTE = "Arial"
COR_CABECALHO = "4A2C5E"
F_CAB = Font(name=FONTE, size=10, bold=True, color="FFFFFF")
F_TXT = Font(name=FONTE, size=10)
FILL_CAB = PatternFill("solid", fgColor=COR_CABECALHO)
FMT_INT = "#,##0"
FMT_DEC = "#,##0.00"
FMT_PCT = "0.0%"


def _carregar_lojas():
    """CNPJ -> 'código - nome' a partir de ref/lojas.csv (a mesma fonte do dim_loja)."""
    arq = RAIZ / "ref" / "lojas.csv"
    if not arq.exists():
        return {}
    with open(arq, encoding="utf-8") as f:
        return {r["cnpj"]: f"{r['codigo_loja']} - {r['nome_loja']}"
                for r in sorted(csv.DictReader(f), key=lambda r: int(r["codigo_loja"]))}


LOJAS = _carregar_lojas()


def conectar():
    """Conexão somente leitura ao analise.duckdb. Rode `python adhoc/setup.py` antes, se o banco não existir."""
    if not BANCO.exists():
        raise FileNotFoundError(f"{BANCO} não existe. Rode: python adhoc/setup.py")
    con = duckdb.connect(str(BANCO), read_only=True)
    # as views usam caminhos relativos à raiz do repositório
    con.execute(f"set file_search_path = '{RAIZ.as_posix()}'")
    con.execute("load excel")
    return con


def consulta(sql, params=None, con=None):
    """Executa o SQL e devolve um DataFrame pandas. Sem `con`, abre e fecha uma conexão.

    `params` preenche os `?` ou `$nome` do SQL, ex.: consulta("... where cnpj = ?", ["507..."]).
    """
    if con is not None:
        return con.execute(sql, params).df()
    with conectar() as c:
        return c.execute(sql, params).df()


def _formato(nome, serie):
    if not pd.api.types.is_numeric_dtype(serie) or pd.api.types.is_bool_dtype(serie):
        return None
    if nome.lower().startswith(("pct", "%")) or nome.lower().endswith("%"):
        return FMT_PCT
    valores = serie.dropna()
    if pd.api.types.is_integer_dtype(serie) or (len(valores) and (valores % 1 == 0).all()):
        return FMT_INT
    return FMT_DEC


def exportar_excel(df, nome, formatos=None):
    """Grava o DataFrame em adhoc/saidas/AAAA-MM-DD_<nome>.xlsx e devolve o caminho.

    Cabeçalho formatado, colunas autoajustadas e números com separador de milhar.
    O formato é deduzido pelo tipo (inteiro, decimal, ou % quando o nome começa com 'pct');
    `formatos` sobrescreve por coluna, ex.: {"valor_custo": 'R$ #,##0.00'}.
    """
    SAIDAS.mkdir(exist_ok=True)
    arq = SAIDAS / f"{dt.date.today():%Y-%m-%d}_{nome}.xlsx"
    formatos = formatos or {}

    with pd.ExcelWriter(arq, engine="openpyxl") as xw:
        df.to_excel(xw, index=False, sheet_name=nome[:31])
        ws = xw.sheets[nome[:31]]

        for j, col in enumerate(df.columns, start=1):
            letra = get_column_letter(j)
            cab = ws.cell(row=1, column=j)
            cab.font, cab.fill = F_CAB, FILL_CAB
            cab.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            fmt = formatos.get(col) or _formato(str(col), df[col])
            for (cel,) in ws.iter_rows(min_row=2, min_col=j, max_col=j):
                cel.font = F_TXT
                if fmt:
                    cel.number_format = fmt

            # largura pelo maior texto (aproxima o separador de milhar)
            textos = [str(col)] + [f"{v:,.2f}" if isinstance(v, float) else str(v) for v in df[col].dropna()]
            extra = 3 if fmt and "R$" in fmt else 0
            ws.column_dimensions[letra].width = min(max(len(t) for t in textos) + 2 + extra, 60)

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    return arq
