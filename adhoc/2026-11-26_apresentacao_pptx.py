"""PowerPoint da apresentação comercial (capa + ranking dos 20 mais vendidos da coleção).

Lê os JSONs gerados por adhoc/2026-11-26_apresentacao_comercial.py e monta o .pptx no visual do
moodboard da Karamello: fundo branco, vinho #8F1616 de destaque, títulos em Arial Bold com serifa
itálica (Times New Roman Italic), rótulos em caixa alta espaçada, capa escura com foto à direita.

Cada card do ranking tem um espaço de foto de verdade do PowerPoint (espaço reservado de imagem):
clique no ícone, escolha a foto e ela se ajusta ao quadro. Enquanto não houver foto, aparece um
quadro claro com a referência, para achar o produto certo.

Uso:
    python adhoc/2026-11-26_apresentacao_comercial.py   # gera os JSONs
    python adhoc/2026-11-26_apresentacao_pptx.py        # gera o .pptx na mesma pasta
    python adhoc/2026-11-26_apresentacao_pptx.py --entrada C:/.../saidas/2026-11-26_apresentacao_comercial
"""
import argparse
import datetime as dt
import json
import re
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

ADHOC = Path(__file__).resolve().parent
ap = argparse.ArgumentParser()
ap.add_argument("--entrada", default=str(ADHOC / "saidas" / "2026-11-26_apresentacao_comercial"),
                help="pasta com os JSONs do script de dados")
ap.add_argument("--saida", help="arquivo .pptx (padrão: status_comercial_<data>.pptx na pasta de entrada)")
args = ap.parse_args()
ENTRADA = Path(args.entrada)

# ---------- identidade visual (moodboard Karamello) ----------
INK, VINHO, CREME, CARAMELO = "141414", "8F1616", "F6F1E8", "B8723A"
BRANCO, CINZA, CINZA_CLARO, FOTO_BG = "FFFFFF", "6B6560", "8C8279", "F1ECE4"
SANS, SERIFA = "Arial", "Times New Roman"
SW, SH = 13.333, 7.5
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"

# ---------- dados ----------
top = json.loads((ENTRADA / "1_top20.json").read_text(encoding="utf-8"))
part = json.loads((ENTRADA / "3_part_colecao.json").read_text(encoding="utf-8"))
PRODUTOS = top["blocos"]["dados"]
COLECAO = top["colecao"]
DATA_INI = dt.date.fromisoformat(top["data_ini"])
DATA_REF = dt.date.fromisoformat(top["data_ref"])
pecas_col = part["blocos"]["Peças por mês"]
TOTAL_COLECAO = next(r["Total"] for r in pecas_col if r["colecao"] == COLECAO)
TOTAL_REDE = sum(r["Total"] for r in pecas_col)


def nome_colecao(c):
    """'VERÃO26 - RIO' -> 'Verão 26 – Rio'."""
    c = re.sub(r"(\D)(\d)", r"\1 \2", c.title())
    return c.replace(" - ", " – ")


def n(v):
    return f"{v:,.0f}".replace(",", ".")


def pct(v, casas=1):
    return f"{v * 100:.{casas}f}%".replace(".", ",")


COL = nome_colecao(COLECAO)
PERIODO = f"{DATA_INI:%d/%m} a {DATA_REF:%d/%m/%Y}"


# ---------- helpers de texto ----------
def cor(hexa):
    return RGBColor.from_string(hexa)


def texto(shapes, x, y, w, h, paragrafos, anchor=MSO_ANCHOR.TOP, nome=None, rot=None):
    """paragrafos: lista de (runs, opções do parágrafo); runs: lista de (texto, opções)."""
    tb = shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if nome:
        tb.name = nome
    if rot is not None:
        tb.rotation = rot
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    for i, (runs, po) in enumerate(paragrafos):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = po.get("align", PP_ALIGN.LEFT)
        if "antes" in po:
            p.space_before = Pt(po["antes"])
        if "linha" in po:
            p.line_spacing = po["linha"]
        for t, o in runs:
            r = p.add_run()
            r.text = t
            f = r.font
            f.name = o.get("fonte", SANS)
            f.size = Pt(o.get("tam", 12))
            f.bold = o.get("negrito", False)
            f.italic = o.get("italico", False)
            f.color.rgb = cor(o.get("cor", INK))
            if o.get("esp"):
                r._r.get_or_add_rPr().set("spc", str(int(o["esp"] * 100)))
    return tb


def rotulo(t, tam=10, c=INK, esp=2.5, negrito=False):
    """Rótulo em caixa alta com letras espaçadas (estilo do moodboard)."""
    return (t.upper(), {"tam": tam, "cor": c, "esp": esp, "negrito": negrito})


def retangulo(shapes, x, y, w, h, fill, nome=None, linha=None, forma=MSO_SHAPE.RECTANGLE):
    s = shapes.add_shape(forma, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill:
        s.fill.solid()
        s.fill.fore_color.rgb = cor(fill)
    else:
        s.fill.background()
    if linha:
        s.line.color.rgb = cor(linha[0])
        s.line.width = Pt(linha[1])
    else:
        s.line.fill.background()
    s.shadow.inherit = False
    # sem sombra também em leitores que seguem o estilo do tema (LibreOffice)
    s._element.find(f".//{{{NS_A}}}effectRef").set("idx", "0")
    if nome:
        s.name = nome
    return s


def para_tras(shape):
    """Manda a forma para o fundo da página (atrás dos espaços de foto)."""
    tree = shape._element.getparent()
    tree.remove(shape._element)
    tree.insert(2, shape._element)


# ---------- apresentação, tema e layouts ----------
prs = Presentation()
k = Inches(SW) / prs.slide_width
prs.slide_width, prs.slide_height = Inches(SW), Inches(SH)

# tema: fontes Arial e paleta da marca (para quem editar no PowerPoint)
tema = prs.slide_master.part.part_related_by(RT.THEME)
xml = etree.fromstring(tema.blob)
for tag, val in {"dk1": INK, "lt1": BRANCO, "dk2": VINHO, "lt2": CREME, "accent1": VINHO,
                 "accent2": CARAMELO, "accent3": INK, "accent4": CINZA, "accent5": "D9CFC1",
                 "accent6": "5E4B3C"}.items():
    el = xml.find(f".//{{{NS_A}}}clrScheme/{{{NS_A}}}{tag}")
    for c in list(el):
        el.remove(c)
    etree.SubElement(el, f"{{{NS_A}}}srgbClr", val=val)
xml.find(f".//{{{NS_A}}}clrScheme").set("name", "Karamello")
for tag in ("majorFont", "minorFont"):
    xml.find(f".//{{{NS_A}}}{tag}/{{{NS_A}}}latin").set("typeface", SANS)
tema._blob = etree.tostring(xml, xml_declaration=True, encoding="UTF-8", standalone=True)

# o modelo padrão é 4:3: estica na horizontal o que ficou de master e layouts
lay = {l.name: l for l in prs.slide_layouts}
for nome in ["Title and Content", "Section Header", "Two Content", "Comparison", "Content with Caption",
             "Title and Vertical Text", "Vertical Title and Text"]:
    prs.slide_layouts.remove(lay[nome])
for parte in [prs.slide_master, *prs.slide_layouts]:
    for s in parte.shapes:
        if s.left is not None and s.width is not None:
            s.left, s.width = int(s.left * k), int(s.width * k)


def limpar_layout(layout, nome, fundo=None):
    cSld = layout._element.cSld
    cSld.set("name", nome)
    layout._element.set("showMasterSp", "0")
    tree = cSld.spTree
    for el in list(tree)[2:]:
        tree.remove(el)
    if fundo:
        bg = etree.fromstring(
            f'<p:bg xmlns:p="{NS_P}" xmlns:a="{NS_A}"><p:bgPr><a:solidFill><a:srgbClr val="{fundo}"/>'
            f'</a:solidFill><a:effectLst/></p:bgPr></p:bg>')
        cSld.insert(0, bg)
    return tree


def espaco_foto(tree, idx, nome, x, y, w, h, prompt="Inserir foto"):
    sp = etree.fromstring(f"""
<p:sp xmlns:p="{NS_P}" xmlns:a="{NS_A}">
  <p:nvSpPr><p:cNvPr id="{100 + idx}" name="{nome}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
    <p:nvPr><p:ph type="pic" sz="quarter" idx="{idx}"/></p:nvPr></p:nvSpPr>
  <p:spPr><a:xfrm><a:off x="{Inches(x)}" y="{Inches(y)}"/><a:ext cx="{Inches(w)}" cy="{Inches(h)}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
  <p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle><a:lvl1pPr marL="0" indent="0" algn="ctr"><a:buNone/>
    <a:defRPr sz="1000"><a:solidFill><a:srgbClr val="{CINZA_CLARO}"/></a:solidFill><a:latin typeface="{SANS}"/></a:defRPr>
    </a:lvl1pPr></a:lstStyle><a:p><a:r><a:rPr lang="pt-BR"/><a:t>{prompt}</a:t></a:r></a:p></p:txBody>
</p:sp>""")
    tree.append(sp)


# layout "Capa": fundo quase preto, foto na metade direita
L_CAPA = lay["Title Slide"]
tree = limpar_layout(L_CAPA, "Capa", fundo=INK)
FOTO_CAPA = (7.55, 0, SW - 7.55, SH)
espaco_foto(tree, 10, "Foto da capa", *FOTO_CAPA, prompt="Inserir foto da coleção")

# layout "Ranking 10 produtos": grade 5 x 2 com espaço de foto em cada card
MX, GAP_X, CARD_Y0, GAP_Y = 0.55, 0.22, 1.55, 0.24
CW = (SW - 2 * MX - 4 * GAP_X) / 5
ROW_H = (6.82 - CARD_Y0 - GAP_Y) / 2
TXT_H = 0.98
FOTO_H = ROW_H - TXT_H - 0.08
L_RANK = lay["Picture with Caption"]
tree = limpar_layout(L_RANK, "Ranking 10 produtos")
CARDS = []
for i in range(10):
    lin, colu = divmod(i, 5)
    x, y = MX + colu * (CW + GAP_X), CARD_Y0 + lin * (ROW_H + GAP_Y)
    CARDS.append((x, y))
    espaco_foto(tree, 11 + i, f"Foto {i + 1:02d}", x, y, CW, FOTO_H)


def cabecalho(slide, c=INK):
    texto(slide.shapes, 0.55, 0.3, 6, 0.25, [([rotulo("Karamello Rio · Status comercial", c=c)], {})],
          nome="Cabeçalho")


def rodape(slide, pag, total, c=INK, nota=None):
    texto(slide.shapes, 0.55, 7.05, 1.2, 0.22, [([rotulo(f"{pag:02d} / {total:02d}  →", c=c, esp=2)], {})],
          nome="Número da página")
    if nota:
        texto(slide.shapes, 1.9, 7.05, SW - 0.55 - 1.9, 0.22,
              [([(nota, {"tam": 10, "cor": CINZA})], {"align": PP_ALIGN.RIGHT})], nome="Nota")


TOTAL_PAG = 3

# ---------- slide 1: capa ----------
s = prs.slides.add_slide(L_CAPA)
s.placeholders[10].name = "Foto da capa"
fundo_foto = retangulo(s.shapes, *FOTO_CAPA, "222020", nome="Fundo da foto")
tf = fundo_foto.text_frame
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
r = tf.paragraphs[0].add_run()
tf.paragraphs[0].alignment = PP_ALIGN.CENTER
r.text = "FOTO DA COLEÇÃO"
r.font.name, r.font.size, r.font.color.rgb = SANS, Pt(10), cor(CINZA_CLARO)
r._r.get_or_add_rPr().set("spc", "250")
para_tras(fundo_foto)
linha = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(1.0), 0, Inches(1.0), Inches(SH))
linha.line.color.rgb, linha.line.width = cor("4A4644"), Pt(0.75)
linha.name = "Linha vertical"
texto(s.shapes, 0.55 - 2.4, SH / 2 - 0.13, 4.8 + 0.1, 0.26,
      [([rotulo(f"Karamello Rio · {COL}", tam=10, c=CREME)], {"align": PP_ALIGN.CENTER})],
      nome="Marca vertical", rot=270)
texto(s.shapes, 1.45, 0.62, 5.8, 0.25,
      [([rotulo(f"Status comercial · {DATA_REF:%d/%m/%Y}", c=CREME)], {})], nome="Rótulo")
texto(s.shapes, 1.45, 2.35, 5.9, 1.9,
      [([("STATUS", {"tam": 54, "negrito": True, "cor": CREME, "esp": 3})], {"linha": 0.9}),
       ([("COMERCIAL", {"tam": 54, "negrito": True, "cor": CREME, "esp": 3})], {"linha": 0.9})],
      anchor=MSO_ANCHOR.BOTTOM, nome="Título")
texto(s.shapes, 1.45, 4.45, 5.9, 0.9,
      [([("Os mais vendidos da coleção ", {"tam": 20, "cor": CREME}),
         (f"{COL}.", {"tam": 24, "cor": CREME, "fonte": SERIFA, "italico": True})], {})],
      nome="Subtítulo")
texto(s.shapes, 1.45, 6.55, 5.0, 0.3,
      [([(f"Vendas de {PERIODO} · rede toda (7 lojas)", {"tam": 11, "cor": "B8B0A6"})], {})],
      nome="Período")
texto(s.shapes, 6.6, 6.5, 0.6, 0.4, [([("→", {"tam": 22, "cor": CREME})], {})], nome="Seta")

# ---------- slides 2 e 3: ranking ----------
NOTA = (f"Peças líquidas (vendas − devoluções), rede toda, {PERIODO}. Estoque da rede em {DATA_REF:%d/%m/%Y}. "
        "Cob. = dias de estoque no ritmo de venda dos últimos 30 dias.")


def estatistica(slide, x, valor, legenda, w=1.85):
    """Número grande em vinho e legenda em caixa alta (cada item da lista `legenda` é uma linha)."""
    texto(slide.shapes, x, 0.5, w, 0.95,
          [([(valor, {"tam": 26, "negrito": True, "cor": VINHO})], {})]
          + [([rotulo(l, tam=10, c=CINZA, esp=1.5)], {"antes": 2 if j == 0 else 0})
             for j, l in enumerate(legenda)],
          nome=f"Indicador {' '.join(legenda)}")


def card(slide, i, prod):
    x, y = CARDS[i]
    ph = slide.placeholders[11 + i]
    ph.name = f"Foto {prod['rank']:02d} · Ref. {prod['referencia']}"
    fundo = retangulo(slide.shapes, x, y, CW, FOTO_H, FOTO_BG, nome=f"Fundo da foto {prod['rank']:02d}")
    tf = fundo.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for j, (t, tam) in enumerate([("FOTO", 10), (f"Ref. {prod['referencia']}", 10)]):
        p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = t
        r.font.name, r.font.size, r.font.color.rgb = SANS, Pt(tam), cor(CINZA_CLARO)
        if j == 0:
            r._r.get_or_add_rPr().set("spc", "250")
    para_tras(fundo)

    est = int(prod["estoque"])
    cob = prod["cobertura_dias"]
    if est == 0:
        detalhe = "Estoque 0 · esgotado"
    elif cob is None:
        detalhe = f"Estoque {n(est)} · sem venda em 30 dias"
    else:
        detalhe = f"Estoque {n(est)} · Cob. {cob:.0f} dias"
    # nome em caixa própria (até 2 linhas, colada na referência) para os números ficarem
    # na mesma altura em todos os cards
    y0 = y + FOTO_H + 0.08
    texto(slide.shapes, x, y0, CW, 0.36,
          [([(f"{prod['rank']:02d}  ", {"tam": 11, "negrito": True, "cor": VINHO}),
             (prod["produto"], {"tam": 10.5, "negrito": True})], {"linha": 0.95})],
          anchor=MSO_ANCHOR.BOTTOM, nome=f"Nome {prod['rank']:02d}")
    texto(slide.shapes, x, y0 + 0.38, CW, TXT_H - 0.38,
          [([(f"Ref. {prod['referencia']}", {"tam": 10, "cor": CINZA})], {}),
           ([(f"{n(prod['pecas'])} peças", {"tam": 15, "negrito": True, "cor": VINHO}),
             (f"  ·  {pct(prod['pct_pecas_colecao'])} da coleção", {"tam": 10})], {"antes": 2}),
           ([(detalhe, {"tam": 10, "cor": CINZA})], {"antes": 1})],
          nome=f"Números {prod['rank']:02d}")


for pag, (ini, fim, cauda) in enumerate([(0, 10, "da coleção."), (10, 20, "do 11º ao 20º.")], start=2):
    grupo = PRODUTOS[ini:fim]
    s = prs.slides.add_slide(L_RANK)
    cabecalho(s)
    texto(s.shapes, 0.55, 0.62, 7.2, 0.75,
          [([("Os mais vendidos ", {"tam": 30, "negrito": True}),
             (cauda, {"tam": 34, "cor": VINHO, "fonte": SERIFA, "italico": True})], {})],
          anchor=MSO_ANCHOR.BOTTOM, nome="Título")
    pecas_grupo = sum(p["pecas"] for p in grupo)
    estatistica(s, 7.6, n(TOTAL_COLECAO), ["peças vendidas", "da coleção"])
    estatistica(s, 9.45, pct(TOTAL_COLECAO / TOTAL_REDE, 0), ["das peças", "da rede"])
    estatistica(s, 11.1, pct(pecas_grupo / TOTAL_COLECAO, 0), ["da coleção", "nestes 10"], w=1.68)
    for i, prod in enumerate(grupo):
        card(s, i, prod)
    rodape(s, pag, TOTAL_PAG, nota=NOTA)

saida = Path(args.saida) if args.saida else ENTRADA / f"status_comercial_{DATA_REF:%Y-%m-%d}.pptx"
prs.save(saida)
print(f"PowerPoint: {saida}")
