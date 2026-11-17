"""PDF por loja do relatório de estoque das coleções anteriores (aba Detalhe).

Pedido (17/11/2026): um PDF por loja, sem a Matriz, com a lista de referências da aba Detalhe do
2026-11-17_estoque_colecoes_anteriores.xlsx: estoque, preço original, preço atual e % de desconto
(as colunas de valor do estoque ficam só no Excel). Cada loja cabe em UMA
página A4 retrato: a tabela é reduzida para caber e textos longos (coleção, produto) podem ser
cortados. Não entra no pipeline nem no relatorios_pdf.yaml: roda sob demanda.

Visual: o mesmo dos PDFs do pipeline (reaproveita aplicar_layout, converter_pdf e publicar do
pdf_relatorios.py): Arial, bordas cinza, nota na linha 1, cabeçalho roxo,
"Página X de N" no rodapé.

Uso (depois de gerar o Excel com 2026-11-17_estoque_colecoes_anteriores.py):
    python adhoc/2026-11-17_estoque_colecoes_anteriores_pdf.py
    python adhoc/2026-11-17_estoque_colecoes_anteriores_pdf.py --excel C:/.../arquivo.xlsx

Saída: adhoc/saidas/2026-11-17_estoque_colecoes_anteriores_pdf/estoque_colecoes_anteriores_<loja>_AAAA-MM-DD.pdf
"""
import argparse
import datetime as dt
import sys
import tempfile
import unicodedata
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

ADHOC = Path(__file__).resolve().parent
RAIZ = ADHOC.parent
sys.path.insert(0, str(RAIZ))
from pdf_relatorios import (PADRAO_RELATORIO, ErroPDF, aplicar_layout, converter_pdf,  # noqa: E402
                            localizar_soffice, publicar)

ap = argparse.ArgumentParser()
ap.add_argument("--excel", default=str(ADHOC / "saidas" / "2026-11-17_estoque_colecoes_anteriores.xlsx"))
ap.add_argument("--saida", default=str(ADHOC / "saidas" / "2026-11-17_estoque_colecoes_anteriores_pdf"))
ap.add_argument("--sem-loja", nargs="*", default=["1 - Matriz"], help="lojas que ficam de fora")
args = ap.parse_args()

EXCEL, SAIDA = Path(args.excel), Path(args.saida)
if not EXCEL.is_file():
    sys.exit(f"Excel não encontrado: {EXCEL} (rode 2026-11-17_estoque_colecoes_anteriores.py antes)")

# ---------- dados: aba Detalhe (cabeçalho na linha 4) e coleção atual da aba Notas ----------
det = pd.read_excel(EXCEL, sheet_name="Detalhe", header=3, dtype={"Referência": str})
det = det[det["Loja"].notna() & (det["Loja"] != "Total")]
notas = pd.read_excel(EXCEL, sheet_name="Notas", header=2)
col_atual = notas.loc[notas["Item"] == "Coleção atual (excluída)", "Descrição"].iloc[0].split(" — ")[0]
data_excel = dt.datetime.fromtimestamp(EXCEL.stat().st_mtime)

COLUNAS = ["Coleção", "Referência", "Produto", "Categoria", "Subcategoria", "Estoque atual (peças)",
           "Preço de venda original (R$)", "Preço de venda atual (R$)", "% de desconto"]
FORMATOS = {"Estoque atual (peças)": "#,##0", "Preço de venda original (R$)": "R$ #,##0.00",
            "Preço de venda atual (R$)": "R$ #,##0.00", "% de desconto": "0%"}
SEM_VALOR = "—"   # referência sem preço original registrado
CFG = {**PADRAO_RELATORIO, "titulo": None, "fonte_pt": 10, "repetir_linhas": "1:3",
       "colunas": {
           # sem quebra de linha: cada referência ocupa uma linha só (texto longo é cortado)
           "Coleção": 20,
           "Referência": {"largura": 11, "alinhamento": "centro"},
           "Produto": 32,
           "Categoria": 11,
           "Subcategoria": 12,
           "Estoque atual (peças)": 8,
           "Preço de venda original (R$)": {"largura": 12, "alinhamento": "direita"},
           "Preço de venda atual (R$)": {"largura": 12, "alinhamento": "direita"},
           "% de desconto": {"largura": 10, "alinhamento": "direita"},
       }}
CAB_FONT = Font(name="Arial", bold=True, color="FFFFFF")
CAB_FILL = PatternFill("solid", fgColor="4A2C5E")
TOT_FILL = PatternFill("solid", fgColor="EDE7F1")


def sem_acento(txt):
    return "".join(c for c in unicodedata.normalize("NFKD", txt) if not unicodedata.combining(c))


def montar_xlsx(loja, df, destino):
    """Planilha no layout do gold (nota na linha 1, cabeçalho na 3) para o aplicar_layout."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Estoque"
    ws["A1"] = (f"{loja} · coleções anteriores (fora a coleção atual, {col_atual}) · "
                f"{df['Referência'].nunique()} referências · estoque da carga de {data_excel:%d/%m/%Y}")
    ws["A2"] = ("Original = maior preço de tabela registrado no Microvix (desde 30/06/2026). "
                "Desconto = 1 − atual ÷ original. Estoque = soma dos SKUs com saldo positivo.")
    for j, col in enumerate(COLUNAS, start=1):
        c = ws.cell(3, j, col)
        c.font, c.fill = CAB_FONT, CAB_FILL
    linhas = df[COLUNAS].itertuples(index=False)
    i = 3
    for i, row in enumerate(linhas, start=4):
        for j, (col, v) in enumerate(zip(COLUNAS, row), start=1):
            if pd.isna(v):
                v = SEM_VALOR if col in ("Preço de venda original (R$)", "% de desconto") else None
            c = ws.cell(i, j, v)
            if col in FORMATOS:
                c.number_format = FORMATOS[col]
    i += 1
    valores = {"Coleção": "Total", "Estoque atual (peças)": df["Estoque atual (peças)"].sum()}
    for j, col in enumerate(COLUNAS, start=1):
        v = valores.get(col)
        c = ws.cell(i, j, int(v) if col == "Estoque atual (peças)" else v)
        c.font, c.fill = Font(name="Arial", bold=True), TOT_FILL
        if col in FORMATOS:
            c.number_format = FORMATOS[col]
    wb.save(destino)
    return len(df)


agora = dt.datetime.now()
soffice = localizar_soffice()
lojas = [l for l in sorted(det["Loja"].unique(), key=lambda s: int(s.split(" - ")[0])) if l not in args.sem_loja]
print(f"Lojas: {', '.join(lojas)}  (fora: {', '.join(args.sem_loja)})")

with tempfile.TemporaryDirectory(prefix="karamello_pdf_") as tmp:
    tmp = Path(tmp)
    for loja in lojas:
        df = det[det["Loja"] == loja]
        nome = sem_acento(loja).replace(" - ", "_").replace(" ", "_")
        xlsx = tmp / f"estoque_colecoes_anteriores_{nome}.xlsx"
        n = montar_xlsx(loja, df, xlsx)
        wb = load_workbook(xlsx)
        avisos = []
        aplicar_layout(wb.active, {**CFG, "titulo": f"Karamello · Estoque de Coleções Anteriores · {loja}"},
                       agora, avisos)
        ws = wb.active
        ws.page_setup.orientation = "portrait"   # uma página A4 em pé por loja
        ws.page_setup.fitToHeight = 1
        ws.page_margins.left = ws.page_margins.right = 0.3
        ws.page_margins.top = ws.page_margins.bottom = 0.6
        wb.save(xlsx)
        for a in avisos:
            print(f"  aviso: {a}")
        try:
            pdf = converter_pdf(soffice, xlsx, tmp)
            destino = SAIDA / f"{xlsx.stem}_{agora:%Y-%m-%d}.pdf"
            publicar(pdf, destino)
        except ErroPDF as e:
            print(f"  ERRO em {loja}: {e}")
            continue
        print(f"  {destino.name}  ({n} referências, {destino.stat().st_size / 1024:.0f} KB)")
print(f"Pasta: {SAIDA}")
