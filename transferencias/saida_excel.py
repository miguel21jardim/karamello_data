"""Excel da proposta: Resumo, Proposta, Separação, Sobras, Falta, Ranking de produtos, Dados ruins, Notas.

As abas de tabela têm o cabeçalho na linha 1 (padrão das planilhas novas, para o Power BI ler sem ajuste).
Resumo e Notas têm vários blocos, cada um com título.
"""
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .relatorio import Entrega

ROXO = "4A2C5E"
F_CAB = Font(name="Arial", bold=True, color="FFFFFF")
FILL_CAB = PatternFill("solid", fgColor=ROXO)
F_TIT = Font(name="Arial", bold=True, size=12, color=ROXO)
F_TXT = Font(name="Arial")
F_NOTA = Font(name="Arial", italic=True, color="666666")
AMARELO = PatternFill("solid", fgColor="FFE699")
STATUS = {"OK": PatternFill("solid", fgColor="C6EFCE"), "FALHA": PatternFill("solid", fgColor="FFC7CE"),
          "EXPLICAR": AMARELO, "PENDENTE": AMARELO}


def formato(col: str) -> str | None:
    c = col.lower()
    if "(r$)" in c or c.startswith("faturamento"):
        return "R$ #,##0.00"
    if c.startswith("cobertura") or c == "demanda/dia":
        return "0.0"
    if c.startswith("%"):
        return "0.0%"
    if c == "data":
        return "dd/mm/yyyy"
    return None


def escrever_tabela(ws, df: pd.DataFrame, linha: int = 1, col: int = 1, larguras: bool = True,
                    destaque: dict | None = None) -> int:
    """Escreve df com cabeçalho na `linha`. Devolve a próxima linha livre."""
    for j, nome in enumerate(df.columns, start=col):
        c = ws.cell(linha, j, str(nome))
        c.font, c.fill = F_CAB, FILL_CAB
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(df.itertuples(index=False), start=linha + 1):
        for j, v in enumerate(row, start=col):
            if v is pd.NA or (isinstance(v, float) and pd.isna(v)) or v is pd.NaT:
                v = None
            elif hasattr(v, "item"):
                v = v.item()
            c = ws.cell(i, j, v)
            c.font = F_TXT
    for j, nome in enumerate(df.columns, start=col):
        fmt = formato(str(nome))
        if fmt:
            for i in range(linha + 1, linha + 1 + len(df)):
                ws.cell(i, j).number_format = fmt
        if destaque and nome in destaque:
            for i, marcar in enumerate(destaque[nome], start=linha + 1):
                if marcar:
                    ws.cell(i, j).fill = AMARELO
        if larguras:
            amostra = [len(str(v)) for v in df[nome].head(300) if v is not None]
            larg = max([min(len(str(nome)), 18)] + amostra) + 2
            atual = ws.column_dimensions[get_column_letter(j)].width or 0
            ws.column_dimensions[get_column_letter(j)].width = max(atual, min(max(larg, 9), 50))
    return linha + len(df) + 2


def aba_tabela(wb, nome: str, df: pd.DataFrame, destaque: dict | None = None):
    ws = wb.create_sheet(nome)
    escrever_tabela(ws, df, destaque=destaque)
    ws.freeze_panes = "A2"
    if len(df):
        ws.auto_filter.ref = f"A1:{get_column_letter(len(df.columns))}{len(df) + 1}"
    ws.row_dimensions[1].height = 32
    return ws


def salvar(ent: Entrega, caminho: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumo"
    ws["A1"] = f"Proposta de transferência entre lojas · dados até {ent.data_ref:%d/%m/%Y}"
    ws["A1"].font = Font(name="Arial", bold=True, size=14, color=ROXO)
    i = 3
    blocos = [("Indicadores", ent.resumo["kpis"]),
              ("Cobertura por loja antes x depois (todas as coleções)", ent.resumo["cobertura"]),
              ("Dispersão da Cobertura", ent.resumo["dispersao"]),
              ("Peças por rota (origem → destino)", ent.resumo["matriz"]),
              ("Rotas", ent.resumo["rotas"]),
              ("Ranking de lojas (geral e por coleção)", ent.resumo["ranking_lojas"])]
    for titulo, df in blocos:
        ws.cell(i, 1, titulo).font = F_TIT
        ini = i + 1
        i = escrever_tabela(ws, df, linha=ini)
        if titulo == "Dispersão da Cobertura":
            for r in range(ini + 1, i - 1):
                if str(ws.cell(r, 1).value).startswith("%"):
                    ws.cell(r, 2).number_format = ws.cell(r, 3).number_format = "0.0%"
        i += 1
    ws.column_dimensions["A"].width = 55

    aba_tabela(wb, "Proposta", ent.proposta,
               {"Idade do estoque na origem (dias)": ent.destaque_implantacao.get("Proposta", [])})
    aba_tabela(wb, "Separação por origem", ent.separacao)
    aba_tabela(wb, "Sobras sem destino", ent.sobras,
               {"Idade do estoque (dias)": ent.destaque_implantacao.get("Sobras sem destino", [])})
    aba_tabela(wb, "Falta sem solução", ent.falta)
    aba_tabela(wb, "Ranking de produtos", ent.ranking_produtos)
    aba_tabela(wb, "Dados ruins", ent.dados_ruins)

    ws = wb.create_sheet("Notas")
    ws["A1"], ws["A1"].font = "Notas e regras", F_TIT
    i = escrever_tabela(ws, ent.notas, linha=2, larguras=False)
    ws.cell(i, 1, "Critérios de aceite (seção G)").font = F_TIT
    ini = i + 1
    i = escrever_tabela(ws, ent.conferencias, linha=ini, larguras=False)
    for r in range(ini + 1, i - 1):
        st = ws.cell(r, 3).value
        if st in STATUS:
            ws.cell(r, 3).fill = STATUS[st]
    ws.cell(i, 1, "Parâmetros (transferencias.yaml)").font = F_TIT
    escrever_tabela(ws, ent.parametros, linha=i + 1, larguras=False)
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 45, 110
    ws.column_dimensions["C"].width = 12
    for row in ws.iter_rows(min_row=3, max_col=3):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")

    caminho.parent.mkdir(parents=True, exist_ok=True)
    wb.save(caminho)
    return caminho
