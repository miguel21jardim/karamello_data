"""PDFs da proposta (LibreOffice headless, mesmo mecanismo e estilo do pdf_relatorios.py).

- proposta_transferencia_AAAA-MM-DD.pdf (gestão): Resumo com gráfico da Cobertura antes x depois,
  Proposta por SKU (ordem R8), Sobras sem destino (por referência x loja; o SKU fica no Excel) e
  Falta sem solução.
- separacao_por_loja_AAAA-MM-DD.pdf (operação): uma loja de origem por página, com coluna para marcar.
"""
import datetime as dt
import tempfile
from pathlib import Path

import matplotlib
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.pagebreak import Break

from pdf_relatorios import PADRAO_RELATORIO, aplicar_layout, converter_pdf, localizar_soffice, publicar

from .relatorio import Entrega
from .saida_excel import F_CAB, FILL_CAB, ROXO, formato

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402

CINZA = "666666"
LILAS = "C9B6D9"

COLS_PROPOSTA = {   # coluna do Excel -> (rótulo no PDF, largura, alinhamento)
    "Posição no ranking (geral)": ("Rank", 6, "centro"),
    "Loja de origem": ("Origem", 11, None), "Loja de destino": ("Destino", 11, None),
    "Referência": ("Ref.", 9, "centro"), "Produto": ("Produto", 30, None),
    "Cor": ("Cor", 15, None), "Tamanho": ("Tam.", 6, "centro"),
    "Peças sugeridas": ("Peças", 7, "centro"),
    "Estoque origem (SKU)": ("Est. origem SKU", 8, "centro"),
    "Estoque destino (SKU)": ("Est. destino SKU", 8, "centro"),
    "Estoque origem (ref.)": ("Est. origem ref.", 8, "centro"),
    "Estoque destino (ref.)": ("Est. destino ref.", 8, "centro"),
    "Cobertura origem antes": ("Cob. origem antes", 8, "direita"),
    "Cobertura origem depois": ("Cob. origem depois", 8, "direita"),
    "Cobertura destino antes": ("Cob. destino antes", 8, "direita"),
    "Cobertura destino depois": ("Cob. destino depois", 8, "direita"),
    "Motivo": ("Motivo", 11, "centro"),
}


def _cfg(titulo: str, colunas: dict, fonte: int = 9) -> dict:
    return {**PADRAO_RELATORIO, "titulo": titulo, "fonte_pt": fonte, "repetir_linhas": "1:3",
            "colunas": {rot: {"largura": w, **({"alinhamento": a} if a else {})} for rot, w, a in colunas}}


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
            if v is pd.NA or (isinstance(v, float) and pd.isna(v)):
                v = None
            elif hasattr(v, "item"):
                v = v.item()
            c = ws.cell(i, j, v)
            fmt = formato(col)
            if fmt:
                c.number_format = fmt
    if df.empty:
        ws.cell(4, 1, "(nenhuma linha)")


def grafico_cobertura(cob: pd.DataFrame, alvo: float, arquivo: Path) -> Path:
    """Barras agrupadas por loja: Cobertura antes x depois, com a linha do alvo."""
    d = cob.dropna(subset=["Cobertura antes (dias)"]).reset_index(drop=True)
    x = range(len(d))
    fig, ax = plt.subplots(figsize=(10, 3.4), dpi=150)
    w = 0.38
    antes = ax.bar([i - w / 2 - 0.01 for i in x], d["Cobertura antes (dias)"], w, color="#" + LILAS, label="Antes")
    depois = ax.bar([i + w / 2 + 0.01 for i in x], d["Cobertura depois (dias)"], w, color="#" + ROXO,
                    label="Depois")
    ax.axhline(alvo, color="#" + CINZA, lw=1, ls="--")
    ax.text(-0.6, alvo + 2, f"alvo {alvo:g} dias", va="bottom", ha="left", fontsize=8, color="#" + CINZA)
    for barras in (antes, depois):
        for b in barras:
            h = b.get_height()
            ax.text(b.get_x() + b.get_width() / 2, h + 2, f"{h:.0f}", ha="center", va="bottom", fontsize=7,
                    color="#333333")
    ax.set_xticks(list(x), d["Loja"], fontsize=9)
    ax.set_ylabel("Cobertura (dias)", fontsize=8, color="#" + CINZA)
    ax.tick_params(axis="y", labelsize=8, colors="#" + CINZA)
    for lado in ("top", "right"):
        ax.spines[lado].set_visible(False)
    ax.spines["left"].set_color("#BFBFBF")
    ax.spines["bottom"].set_color("#BFBFBF")
    ax.grid(axis="y", color="#EEEEEE", lw=0.6)
    ax.set_axisbelow(True)
    ax.legend(frameon=False, fontsize=8, loc="upper left")
    ax.set_title("Cobertura por loja antes x depois da proposta (todas as coleções)", fontsize=10, loc="left",
                 color="#" + ROXO)
    fig.tight_layout()
    fig.savefig(arquivo)
    plt.close(fig)
    return arquivo


def _resumo(ws, ent: Entrega, img: Path, agora: dt.datetime):
    borda = Border(*(Side(style="thin", color="BFBFBF"),) * 4)
    ws["A1"] = f"Proposta de transferência entre lojas · dados até {ent.data_ref:%d/%m/%Y}"
    ws["A1"].font = Font(name="Arial", bold=True, size=14, color=ROXO)
    i = 3

    def bloco(titulo, df, col=1):
        nonlocal i
        ws.cell(i, col, titulo).font = Font(name="Arial", bold=True, size=11, color=ROXO)
        i += 1
        for j, nome in enumerate(df.columns, start=col):
            c = ws.cell(i, j, str(nome))
            c.font, c.fill, c.border = Font(name="Arial", bold=True, size=8, color="FFFFFF"), FILL_CAB, borda
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[i].height = 42
        for row in df.itertuples(index=False):
            i += 1
            for j, (nome, v) in enumerate(zip(df.columns, row), start=col):
                if v is pd.NA or (isinstance(v, float) and pd.isna(v)):
                    v = None
                elif hasattr(v, "item"):
                    v = v.item()
                c = ws.cell(i, j, v)
                c.font, c.border = Font(name="Arial", size=8), borda
                fmt = formato(str(nome))
                if isinstance(v, float) and str(row[0]).startswith("%"):
                    fmt = "0.0%"
                if fmt:
                    c.number_format = fmt
                c.alignment = Alignment(horizontal="left" if j == col else "center", vertical="center",
                                        wrap_text=j == col)
        i += 2

    bloco("Indicadores", ent.resumo["kpis"])
    bloco("Peças por rota (origem → destino)", ent.resumo["matriz"])
    # página 2: gráfico + Cobertura; página 3: ranking de lojas
    ws.row_breaks.append(Break(id=i - 1))
    im = Image(str(img))
    im.width, im.height = 760, 258            # px; 10 x 3,4 pol a 76 px/pol
    ws.add_image(im, f"A{i}")
    i += 15                                   # ~258 px em linhas de 20 px, com folga
    bloco("Cobertura por loja", ent.resumo["cobertura"])
    ws.row_breaks.append(Break(id=i - 1))
    bloco("Dispersão da Cobertura", ent.resumo["dispersao"])
    bloco("Ranking de lojas (geral e por coleção)", ent.resumo["ranking_lojas"])
    ws.column_dimensions["A"].width = 44
    for j in range(2, 16):
        ws.column_dimensions[get_column_letter(j)].width = 12
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.page_margins = PageMargins(left=0.4, right=0.4, top=0.8, bottom=0.8, header=0.35, footer=0.35)
    ws.oddHeader.left.text = "Karamello · Proposta de transferência entre lojas"
    ws.oddHeader.right.text = f"Gerado em {agora:%d/%m/%Y %H:%M}"
    ws.oddFooter.center.text = "Página &P de &N"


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


def gerar(ent: Entrega, pasta: Path, separacao: bool = True) -> list[Path]:
    agora = dt.datetime.now()
    pasta.mkdir(parents=True, exist_ok=True)
    data = f"{ent.data_ref:%Y-%m-%d}"
    feitos = []
    titulo = "Karamello · Proposta de transferência entre lojas"
    nota = (f"Dados até {ent.data_ref:%d/%m/%Y} · coleção atual: {ent.colecao_atual} · Cobertura em dias "
            "(vazio = estoque sem venda na janela)")

    with tempfile.TemporaryDirectory(prefix="karamello_graf_") as tmp:
        img = grafico_cobertura(ent.resumo["cobertura"], float(
            ent.parametros.set_index("Parâmetro").loc["Cobertura alvo (dias)", "Valor"]), Path(tmp) / "cob.png")
        wb = Workbook()
        ws = wb.active
        ws.title = "Resumo"
        _resumo(ws, ent, img, agora)

        prop = ent.proposta[list(COLS_PROPOSTA)].rename(columns={k: v[0] for k, v in COLS_PROPOSTA.items()})
        _tabela(wb.create_sheet("Proposta"), prop, nota,
                "Ordem: produto mais vendido primeiro, depois motivo (ruptura, peça parada, excesso). "
                "Estoque e vendas por SKU e por referência; detalhes e regra aplicada no Excel.")

        s = ent.sobras.groupby(["Loja", "Referência", "Produto", "Coleção"], as_index=False, dropna=False).agg(
            **{"Peças": ("Peças paradas sem destino", "sum"), "SKUs": ("SKU", "nunique"),
               "Idade (dias)": ("Idade do estoque (dias)", "max"), "Dias sem venda": ("Dias sem venda na loja", "max"),
               "Valor a custo (R$)": ("Valor a custo (R$)", "sum"),
               "Valor a preço de tabela (R$)": ("Valor a preço de tabela (R$)", "sum")})
        s = s.sort_values(["Loja", "Valor a custo (R$)"], ascending=[True, False])
        _tabela(wb.create_sheet("Sobras"), s,
                f"Peça parada sem loja receptora (R6): {int(s['Peças'].sum())} peças · "
                f"R$ {s['Valor a custo (R$)'].sum():,.2f} a custo".replace(",", "X").replace(".", ",").replace("X", "."),
                "Insumo para a decisão de promoção (dos donos). Por referência x loja; cor e tamanho na aba "
                "Sobras sem destino do Excel.")

        f = ent.falta[["Loja", "Referência", "Produto", "Coleção", "Posição no ranking (geral)", "Estoque (ref.)",
                       "Em trânsito (ref.)", "Cobertura antes", "Necessidade (peças)", "Atendido (peças)",
                       "Falta (peças)", "Por que não foi atendida"]].rename(
            columns={"Posição no ranking (geral)": "Rank"})
        _tabela(wb.create_sheet("Falta sem solução"), f,
                f"Receptora precisa e nenhuma doadora pode atender: {int(f['Falta (peças)'].sum())} peças "
                "(candidatas a compra ou produção)")

        cfgs = {
            "Proposta": _cfg(titulo + " · Proposta por SKU", [v for v in COLS_PROPOSTA.values()], fonte=8),
            "Sobras": _cfg(titulo + " · Sobras sem destino",
                           [("Loja", 12, None), ("Referência", 11, "centro"), ("Produto", 36, None),
                            ("Coleção", 24, None), ("Peças", 8, "centro"), ("SKUs", 7, "centro"),
                            ("Idade (dias)", 9, "centro"), ("Dias sem venda", 9, "centro"),
                            ("Valor a custo (R$)", 13, "direita"), ("Valor a preço de tabela (R$)", 13, "direita")]),
            "Falta sem solução": _cfg(titulo + " · Falta sem solução",
                                      [("Loja", 11, None), ("Referência", 10, "centro"), ("Produto", 30, None),
                                       ("Coleção", 20, None), ("Rank", 6, "centro"),
                                       ("Estoque (ref.)", 8, "centro"), ("Em trânsito (ref.)", 9, "centro"),
                                       ("Cobertura antes", 9, "direita"), ("Necessidade (peças)", 10, "centro"),
                                       ("Atendido (peças)", 9, "centro"), ("Falta (peças)", 8, "centro"),
                                       ("Por que não foi atendida", 34, None)], fonte=8),
        }
        cfgs["Falta sem solução"]["colunas"]["Por que não foi atendida"]["quebrar_linha"] = True
        cfgs["Proposta"]["colunas"]["Produto"]["quebrar_linha"] = True
        feitos.append(_converter(wb, "proposta_transferencia", pasta / f"proposta_transferencia_{data}.pdf",
                                 cfgs, agora))

    if separacao and len(ent.separacao):
        wb = Workbook()
        wb.remove(wb.active)
        cfgs = {}
        cols = [("Destino", 13, None), ("Referência", 11, "centro"), ("Produto", 38, None), ("Cor", 18, None),
                ("Tamanho", 9, "centro"), ("SKU", 9, "centro"), ("Quantidade", 10, "centro"),
                ("Separado (✓)", 10, "centro")]
        for origem, g in ent.separacao.groupby("Loja de origem"):
            g = g.drop(columns="Loja de origem")
            ws = wb.create_sheet(str(origem)[:31])
            _tabela(ws, g, f"Origem: {origem} · {int(g['Quantidade'].sum())} peças · "
                           f"{g['Destino'].nunique()} destino(s) · dados até {ent.data_ref:%d/%m/%Y}",
                    "Separar e marcar. Lançar a transferência no Microvix depois da conferência.")
            cfgs[ws.title] = _cfg(f"Karamello · Separação · origem {origem}", cols, fonte=10)
            cfgs[ws.title]["colunas"]["Produto"]["quebrar_linha"] = True
        for ws in wb.worksheets:      # faixas alternadas por destino
            ant, faixa = None, False
            for r in range(4, ws.max_row + 1):
                d = ws.cell(r, 1).value
                if ant is not None and d != ant:
                    faixa = not faixa
                if faixa:
                    for c in range(1, 9):
                        ws.cell(r, c).fill = PatternFill("solid", fgColor="F3EEF7")
                ant = d
        feitos.append(_converter(wb, "separacao_por_loja", pasta / f"separacao_por_loja_{data}.pdf", cfgs, agora))
    return feitos
