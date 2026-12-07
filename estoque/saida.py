"""Gravação das saídas: Excel simples (cabeçalho na linha 1, para abrir no Excel e no Power BI sem
ajustes) e Parquet para o Power BI. Estilo igual ao dos outros relatórios (Arial, cabeçalho roxo)."""
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from log_etapa import detalhe

from . import config as C

F_CAB = Font(name="Arial", size=10, bold=True, color="FFFFFF")
F_TXT = Font(name="Arial", size=10)
FILL_CAB = PatternFill("solid", fgColor="4A2C5E")
LIMITE_LINHAS_EXCEL = 1_048_575


def _formato(nome: str, serie: pd.Series):
    if pd.api.types.is_datetime64_any_dtype(serie):
        return "dd/mm/yyyy"
    if not pd.api.types.is_numeric_dtype(serie) or pd.api.types.is_bool_dtype(serie):
        return None
    if nome.startswith(("sell_through", "pct_")):
        return "0.0%"
    valores = serie.dropna()
    if pd.api.types.is_integer_dtype(serie) or (len(valores) and (valores % 1 == 0).all()):
        return "#,##0"
    return "#,##0.00"


def _limpar(df: pd.DataFrame) -> pd.DataFrame:
    """Tipos amigáveis para Excel: datas sem hora, booleanos como Sim/Não, inf -> vazio."""
    df = df.copy()
    for c in df.columns:
        if pd.api.types.is_bool_dtype(df[c]):
            df[c] = df[c].map({True: "Sim", False: "Não"})
        elif pd.api.types.is_float_dtype(df[c]):
            df[c] = df[c].replace([float("inf"), float("-inf")], pd.NA)
        elif pd.api.types.is_datetime64_any_dtype(df[c]):
            df[c] = df[c].dt.normalize()
    return df


def salvar_excel(caminho: Path, abas: list[tuple[str, pd.DataFrame]]) -> None:
    caminho.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(caminho, engine="openpyxl", date_format="dd/mm/yyyy",
                        datetime_format="dd/mm/yyyy") as xw:
        for nome, df in abas:
            if len(df) > LIMITE_LINHAS_EXCEL:
                print(f"  AVISO: aba {nome} tem {len(df)} linhas; o Excel só mostra as primeiras "
                      f"{LIMITE_LINHAS_EXCEL} (use o Parquet)")
                df = df.head(LIMITE_LINHAS_EXCEL)
            df = _limpar(df)
            df.to_excel(xw, sheet_name=nome[:31], index=False)
            ws = xw.sheets[nome[:31]]
            for j, col in enumerate(df.columns, start=1):
                cab = ws.cell(row=1, column=j)
                cab.font, cab.fill = F_CAB, FILL_CAB
                cab.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                fmt = _formato(str(col), df[col])
                if len(df) <= 50_000:  # formatar célula a célula é lento; tabelas grandes ficam sem estilo
                    for (cel,) in ws.iter_rows(min_row=2, min_col=j, max_col=j):
                        cel.font = F_TXT
                        if fmt:
                            cel.number_format = fmt
                amostra = [str(col)] + [str(v) for v in df[col].head(300).dropna()]
                ws.column_dimensions[get_column_letter(j)].width = min(max(len(t) for t in amostra) + 2, 60)
            ws.freeze_panes = "A2"
            if len(df):
                ws.auto_filter.ref = ws.dimensions
    detalhe(f"  {caminho.relative_to(C.RAIZ)}  ({', '.join(f'{n}: {len(d)}' for n, d in abas)})")


def salvar_parquet(caminho: Path, df: pd.DataFrame) -> None:
    caminho.parent.mkdir(parents=True, exist_ok=True)
    df.to_parquet(caminho, index=False)
