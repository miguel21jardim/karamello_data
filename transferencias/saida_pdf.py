"""PDFs da proposta (LibreOffice headless, mesmo mecanismo e estilo do pdf_relatorios.py). Um arquivo por relatório:

- transferencia_lojas_AAAA-MM-DD.pdf  (Loja → Loja): Resumo, Proposta por SKU e a lista de separação,
  uma loja de origem por página.
- transferencia_matriz_AAAA-MM-DD.pdf (Matriz → Lojas): Resumo, Proposta por SKU e a lista de separação na
  Matriz, uma loja de destino por página.
"""
import datetime as dt
import tempfile
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins

from pdf_relatorios import PADRAO_RELATORIO, aplicar_layout, converter_pdf, localizar_soffice, publicar

from .relatorio import LOJAS, Entrega, Relatorio
from .saida_excel import F_CAB, FILL_CAB, ROXO, formato

FAIXA = PatternFill("solid", fgColor="F3EEF7")

COLS_PROPOSTA = {   # coluna do Excel -> (rótulo no PDF, largura, alinhamento)
    LOJAS: {
        "Posição no ranking (geral)": ("Rank", 6, "centro"),
        "Loja de origem": ("Origem", 11, None), "Loja de destino": ("Destino", 11, None),
        "Referência": ("Ref.", 9, "centro"), "Produto": ("Produto", 30, None),
        "Cor": ("Cor", 15, None), "Tamanho": ("Tam.", 6, "centro"),
        "Peças a transferir": ("Peças", 7, "centro"),
        "Origem antes (SKU)": ("Origem antes", 8, "centro"), "Origem depois (SKU)": ("Origem depois", 8, "centro"),
        "Destino antes (SKU)": ("Destino antes", 8, "centro"),
        "Destino depois (SKU)": ("Destino depois", 8, "centro"),
        "Vendas 30d origem (SKU)": ("Vendas 30d origem", 8, "centro"),
        "Vendas 30d destino (SKU)": ("Vendas 30d destino", 8, "centro"),
    },
    "matriz": {
        "Posição no ranking (geral)": ("Rank", 6, "centro"), "Loja de destino": ("Destino", 11, None),
        "Referência": ("Ref.", 9, "centro"), "Produto": ("Produto", 32, None),
        "Cor": ("Cor", 15, None), "Tamanho": ("Tam.", 6, "centro"),
        "Peças a transferir": ("Peças", 7, "centro"),
        "Matriz antes (SKU)": ("Matriz antes", 8, "centro"), "Matriz depois (SKU)": ("Matriz depois", 8, "centro"),
        "Destino depois (SKU)": ("Destino depois", 8, "centro"),
        "Vendas 30d destino (SKU)": ("Vendas 30d destino", 8, "centro"),
        "Vendas 30d destino (ref.)": ("Vendas 30d destino ref.", 9, "centro"),
    },
}
ARQUIVO = {LOJAS: "transferencia_lojas", "matriz": "transferencia_matriz"}


def _cfg(titulo: str, colunas, fonte: int = 9) -> dict:
    return {**PADRAO_RELATORIO, "titulo": titulo, "fonte_pt": fonte, "repetir_linhas": "1:3",
            "colunas": {rot: {"largura": w, **({"alinhamento": a} if a else {})} for rot, w, a in colunas}}


def _valor(v):
    if v is pd.NA or v is pd.NaT or (isinstance(v, float) and pd.isna(v)):
        return None
    return v.item() if hasattr(v, "item") else v


def _tabela(ws, df: pd.DataFrame, nota: str, legenda: str | None = None):
    """Layout esperado pelo aplicar_layout: nota em A1, legenda em A2, cabeçalho na linha 3."""
    ws["A1"] = nota
    if legenda:
        ws["A2"] = legenda
    for j, col in enumerate(df.columns, start=1):
        c = ws.cell(3, j, col)
        c.font, c.fill = F_CAB, FILL_CAB
    for i, row in enumerate(df.itertuples(index=False), start=4):
        for j, (col, v) in enumerate(zip(df.columns, row), start=1):
            c = ws.cell(i, j, _valor(v))
            fmt = formato(col)
            if fmt:
                c.number_format = fmt
    if df.empty:
        ws.cell(4, 1, "(nenhuma linha)")


def _resumo(ws, rel: Relatorio, ent: Entrega, agora: dt.datetime):
    borda = Border(*(Side(style="thin", color="BFBFBF"),) * 4)
    ws["A1"] = f"Transferência {rel.titulo} · dados até {ent.data_ref:%d/%m/%Y}"
    ws["A1"].font = Font(name="Arial", bold=True, size=14, color=ROXO)
    i = 3
    for titulo, df in rel.resumo:
        if df is None or df.empty:
            continue
        ws.cell(i, 1, titulo).font = Font(name="Arial", bold=True, size=11, color=ROXO)
        i += 1
        for j, nome in enumerate(df.columns, start=1):
            c = ws.cell(i, j, str(nome))
            c.font, c.fill, c.border = Font(name="Arial", bold=True, size=8, color="FFFFFF"), FILL_CAB, borda
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[i].height = 32
        for row in df.itertuples(index=False):
            i += 1
            for j, (nome, v) in enumerate(zip(df.columns, row), start=1):
                c = ws.cell(i, j, _valor(v))
                c.font, c.border = Font(name="Arial", size=8), borda
                fmt = formato(str(nome))
                if fmt:
                    c.number_format = fmt
                c.alignment = Alignment(horizontal="left" if j == 1 else "center", vertical="center",
                                        wrap_text=j == 1)
        i += 2
    ws.column_dimensions["A"].width = 44
    for j in range(2, 16):
        ws.column_dimensions[get_column_letter(j)].width = 13
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.page_margins = PageMargins(left=0.4, right=0.4, top=0.8, bottom=0.8, header=0.35, footer=0.35)
    ws.oddHeader.left.text = f"Karamello · Transferência {rel.titulo}"
    ws.oddHeader.right.text = f"Gerado em {agora:%d/%m/%Y %H:%M}"
    ws.oddFooter.center.text = "Página &P de &N"


def _faixas(ws, ncol: int):
    """Faixas alternadas na separação, a cada troca do valor da 1ª coluna."""
    ant, faixa = None, False
    for r in range(4, ws.max_row + 1):
        d = ws.cell(r, 1).value
        if ant is not None and d != ant:
            faixa = not faixa
        if faixa:
            for c in range(1, ncol + 1):
                ws.cell(r, c).fill = FAIXA
        ant = d


def _converter(wb: Workbook, nome: str, destino: Path, cfgs: dict, agora: dt.datetime) -> Path:
    with tempfile.TemporaryDirectory(prefix="karamello_pdf_") as tmp:
        tmp = Path(tmp)
        x = tmp / f"{nome}.xlsx"
        wb.save(x)
        wb = load_workbook(x)
        avisos: list[str] = []
        for aba, cfg in cfgs.items():
            aplicar_layout(wb[aba], cfg, agora, avisos)
            wb[aba].oddHeader.left.text = cfg["titulo"]
        wb.save(x)
        for a in avisos:
            print(f"  aviso PDF: {a}")
        publicar(converter_pdf(localizar_soffice(), x, tmp), destino)
    return destino


def _pdf(rel: Relatorio, ent: Entrega, pasta: Path, agora: dt.datetime) -> Path:
    titulo = f"Karamello · Transferência {rel.titulo}"
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumo"
    _resumo(ws, rel, ent, agora)

    cols = {k: v for k, v in COLS_PROPOSTA[rel.chave].items() if k in rel.proposta.columns}
    prop = rel.proposta[list(cols)].rename(columns={k: v[0] for k, v in cols.items()})
    _tabela(wb.create_sheet("Proposta"), prop,
            f"Dados até {ent.data_ref:%d/%m/%Y} · coleção atual: {ent.colecao_atual} · {rel.pecas} peças em "
            f"{len(rel.proposta)} linhas",
            "Ordem: produto mais vendido primeiro, depois a loja de destino pelo ranking. Antes = saldo + em "
            "trânsito; depois = com todas as linhas deste relatório. Referência inteira e Teto no Excel.")
    cfgs = {"Proposta": _cfg(titulo + " · Proposta por SKU", list(cols.values()), fonte=8)}
    cfgs["Proposta"]["colunas"]["Produto"]["quebrar_linha"] = True

    if rel.chave == LOJAS:
        grupo, outra = "Loja de origem", "Loja de destino"
        cols_sep = [("Destino", 13, None), ("Referência", 11, "centro"), ("Produto", 38, None), ("Cor", 18, None),
                    ("Tamanho", 9, "centro"), ("SKU", 9, "centro"), ("Quantidade", 10, "centro"),
                    ("Separado (✓)", 10, "centro")]
    else:
        grupo, outra = "Loja de destino", None
        cols_sep = [("Referência", 11, "centro"), ("Produto", 42, None), ("Cor", 20, None),
                    ("Tamanho", 9, "centro"), ("SKU", 9, "centro"), ("Quantidade", 10, "centro"),
                    ("Separado (✓)", 10, "centro")]
    for loja, g in rel.separacao.groupby(grupo, sort=False):
        g = g.drop(columns=grupo)
        if outra:
            g = g.rename(columns={outra: "Destino"})
        ws = wb.create_sheet(f"Sep {loja}"[:31])
        if rel.chave == LOJAS:
            nota = (f"Separar na loja {loja} · {int(g['Quantidade'].sum())} peças · {g['Destino'].nunique()} "
                    f"destino(s) · dados até {ent.data_ref:%d/%m/%Y}")
        else:
            nota = (f"Separar na Matriz para {loja} · {int(g['Quantidade'].sum())} peças · "
                    f"dados até {ent.data_ref:%d/%m/%Y}")
        _tabela(ws, g, nota, "Separar e marcar. Lançar a transferência no Microvix depois da conferência.")
        _faixas(ws, len(g.columns))
        rotulo = f"origem {loja}" if rel.chave == LOJAS else f"Matriz → {loja}"
        cfgs[ws.title] = _cfg(f"Karamello · Separação · {rotulo}", cols_sep, fonte=10)
        cfgs[ws.title]["colunas"]["Produto"]["quebrar_linha"] = True
    return _converter(wb, ARQUIVO[rel.chave], pasta / f"{ARQUIVO[rel.chave]}_{ent.data_ref:%Y-%m-%d}.pdf",
                      cfgs, agora)


def gerar(ent: Entrega, pasta: Path) -> list[Path]:
    agora = dt.datetime.now()
    pasta.mkdir(parents=True, exist_ok=True)
    return [_pdf(rel, ent, pasta, agora) for rel in (ent.lojas, ent.matriz)]
