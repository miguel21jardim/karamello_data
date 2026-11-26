"""PowerPoint da apresentação comercial da coleção atual (status comercial).

Slides: capa · ranking dos 20 mais vendidos (2 slides) · categorias mês a mês · participação da coleção ·
resultado discussão produtos (reservado) · cores · tamanhos · comparativo mensal · encerramento.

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
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_MARK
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
for nome in ["Two Content", "Comparison", "Content with Caption",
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


# layout "Galeria de fotos": mosaico de 4 fotos (uma grande, duas empilhadas, uma alta) para
# fotos de roupa ou de clima; é só duplicar o slide ou escolher o layout em Novo slide
GAL_Y, GAL_H, GAL_GAP = 1.95, 6.82 - 1.95, 0.22
_gw = SW - 2 * MX - 2 * GAL_GAP
GAL_W = (_gw * 0.40, _gw * 0.30, _gw * 0.30)
_gx = [MX, MX + GAL_W[0] + GAL_GAP, MX + GAL_W[0] + GAL_W[1] + 2 * GAL_GAP]
_meia = (GAL_H - GAL_GAP) / 2
GALERIA = [("Foto 1", _gx[0], GAL_Y, GAL_W[0], GAL_H),
           ("Foto 2", _gx[1], GAL_Y, GAL_W[1], _meia),
           ("Foto 3", _gx[1], GAL_Y + _meia + GAL_GAP, GAL_W[1], _meia),
           ("Foto 4", _gx[2], GAL_Y, GAL_W[2], GAL_H)]
L_GAL = lay["Title and Content"]
tree = limpar_layout(L_GAL, "Galeria de fotos")
for i, (nome, *pos) in enumerate(GALERIA):
    espaco_foto(tree, 21 + i, nome, *pos)


# layouts sem espaço reservado: conteúdo (branco), destaque (vinho) e encerramento (quase preto)
L_CONT = lay["Blank"]
limpar_layout(L_CONT, "Conteúdo")
L_DESTAQUE = lay["Section Header"]
limpar_layout(L_DESTAQUE, "Destaque", fundo=VINHO)
L_FIM = lay["Title Only"]
limpar_layout(L_FIM, "Encerramento", fundo=INK)


def cabecalho(slide, c=INK):
    texto(slide.shapes, 0.55, 0.3, 6, 0.25, [([rotulo("Karamello Rio · Status comercial", c=c)], {})],
          nome="Cabeçalho")


def rodape(slide, pag, total, c=INK, nota=None):
    texto(slide.shapes, 0.55, 7.05, 1.2, 0.22, [([rotulo(f"{pag:02d} / {total:02d}  →", c=c, esp=2)], {})],
          nome="Número da página")
    if nota:
        texto(slide.shapes, 1.9, 7.05, SW - 0.55 - 1.9, 0.22,
              [([(nota, {"tam": 10, "cor": CINZA})], {"align": PP_ALIGN.RIGHT})], nome="Nota")


TOTAL_PAG = 11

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
      [([("Resultados da coleção ", {"tam": 20, "cor": CREME}),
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

# ---------- dados dos slides de análise ----------
def ler(nome):
    return json.loads((ENTRADA / nome).read_text(encoding="utf-8"))["blocos"]


CAT = ler("2_categorias.json")
PART = ler("3_part_colecao.json")
CORES = ler("5_cores.json")
TAMS = ler("5_tamanhos.json")
COMP = ler("6_comparativo.json")["Coleção atual"]
MESES = [k for k in CAT["Peças por mês"][0] if re.fullmatch(r"[a-z]{3}/\d\d", k)]
ULT = MESES[-1]


def mes_label(m, parcial=True):
    """'nov/26' -> 'Nov*' no mês parcial (o último)."""
    t = m[:3].capitalize()
    return t + ("*" if parcial and m == ULT else "")


MES_EXTENSO = {"jan": "janeiro", "fev": "fevereiro", "mar": "março", "abr": "abril", "mai": "maio", "jun": "junho",
               "jul": "julho", "ago": "agosto", "set": "setembro", "out": "outubro", "nov": "novembro", "dez": "dezembro"}


def extenso(m):
    return MES_EXTENSO[m[:3]]


def reais(v):
    return f"R$ {v:,.0f}".replace(",", ".")


def dec(v, casas=2):
    return f"{v:.{casas}f}".replace(".", ",")


def titulo(slide, forte, italico, leitura=None):
    texto(slide.shapes, 0.55, 0.62, 12.2, 0.75,
          [([(forte + " ", {"tam": 30, "negrito": True}),
             (italico, {"tam": 34, "cor": VINHO, "fonte": SERIFA, "italico": True})], {})],
          anchor=MSO_ANCHOR.BOTTOM, nome="Título")
    if leitura:
        texto(slide.shapes, 0.55, 1.47, 12.2, 0.35, [([(leitura, {"tam": 15, "cor": INK})], {})],
              nome="Leitura")


NOTA_MES = (f"Coleção {COL}, rede toda. Peças líquidas (vendas − devoluções). "
            f"* {mes_label(ULT, False)} parcial: vendas até {DATA_REF:%d/%m/%Y}.")


def estilo_grafico(ch, tam=10):
    ch.font.name, ch.font.size = SANS, Pt(tam)
    ch.font.color.rgb = cor(INK)
    ch.has_legend = False
    ch.has_title = False


def eixo_categorias(ch, tam=11):
    ca = ch.category_axis
    ca.format.line.color.rgb = cor("D9D2C8")
    ca.has_major_gridlines = False
    ca.major_tick_mark = XL_TICK_MARK.NONE
    ca.tick_labels.font.size = Pt(tam)
    ca.tick_labels.font.name = SANS
    ca.tick_labels.font.color.rgb = cor(INK)


def sem_eixo_valores(ch, maximo=None):
    va = ch.value_axis
    va.visible = False
    va.has_major_gridlines = False
    va.has_minor_gridlines = False
    if maximo:
        va.maximum_scale = maximo


def rotulo_ponto(ponto, t, c=BRANCO, tam=10, negrito=False, posicao=None):
    """Rótulo com texto próprio num ponto do gráfico; texto vazio = ponto sem rótulo."""
    if not t:
        return
    dl = ponto.data_label
    tf = dl.text_frame
    tf.text = t
    r = tf.paragraphs[0].runs[0]
    r.font.size, r.font.bold, r.font.name = Pt(tam), negrito, SANS
    r.font.color.rgb = cor(c)
    if posicao is not None:
        dl.position = posicao


def pintar(alvo, c, contorno=None):
    alvo.format.fill.solid()
    alvo.format.fill.fore_color.rgb = cor(c)
    if contorno:
        alvo.format.line.color.rgb = cor(contorno)
        alvo.format.line.width = Pt(0.75)
    else:
        alvo.format.line.fill.background()


CLAROS = {"F4F0E8", "FFFFFF", "F6F1E8"}


def legenda_lista(slide, x, y, itens, w=3.5, alt=0.42):
    """Lista vertical: bolinha da cor, nome e valores à direita (itens: (cor, nome, valor, extra))."""
    for i, (c, nomei, valor, extra) in enumerate(itens):
        yi = y + i * alt
        retangulo(slide.shapes, x, yi + 0.065, 0.17, 0.17, c, forma=MSO_SHAPE.OVAL,
                  linha=("C9BFB3", 0.75) if c.upper() in CLAROS else None, nome=f"Cor {nomei}")
        texto(slide.shapes, x + 0.3, yi, w - 0.3 - 1.5, 0.3, [([(nomei, {"tam": 12})], {})],
              anchor=MSO_ANCHOR.MIDDLE, nome=f"Legenda {nomei}")
        texto(slide.shapes, x + w - 1.5, yi, 1.5, 0.3,
              [([(valor, {"tam": 12, "negrito": True}), (extra, {"tam": 10, "cor": CINZA})],
                {"align": PP_ALIGN.RIGHT})], anchor=MSO_ANCHOR.MIDDLE, nome=f"Valor {nomei}")


def linha_h(slide, x, y, w, c="E3DCD2", larg=0.75):
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y), Inches(x + w), Inches(y))
    ln.line.color.rgb, ln.line.width = cor(c), Pt(larg)
    ln.name = "Linha"
    return ln


def tabela(slide, linhas, colunas, x, y, w, alt, nome):
    tb = slide.shapes.add_table(linhas, colunas, Inches(x), Inches(y), Inches(w), Inches(alt * linhas))
    tb.name = nome
    tbl = tb.table
    # estilo "sem estilo, sem grade": o visual vem das cores de cada célula
    tbl._tbl.tblPr.find(qn("a:tableStyleId")).text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
    tbl.first_row = False
    tbl.horz_banding = False
    for i in range(linhas):
        tbl.rows[i].height = Inches(alt)
    return tbl


def celula(c, t, tam=11, negrito=False, cor_txt=INK, fundo=None, align=PP_ALIGN.CENTER):
    c.margin_left = c.margin_right = Inches(0.06)
    c.margin_top = c.margin_bottom = 0
    c.vertical_anchor = MSO_ANCHOR.MIDDLE
    if fundo:
        c.fill.solid()
        c.fill.fore_color.rgb = cor(fundo)
    else:
        c.fill.background()
    tf = c.text_frame
    tf.text = ""
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = t
    r.font.name, r.font.size, r.font.bold = SANS, Pt(tam), negrito
    r.font.color.rgb = cor(cor_txt)


def mistura(pctv, maxv=0.32):
    """Branco -> vinho conforme a % (mapa de calor)."""
    a = max(0.0, min(1.0, pctv / maxv))
    base, alvo = (0xFF, 0xFF, 0xFF), (0x8F, 0x16, 0x16)
    return "".join(f"{round(b + (t - b) * a):02X}" for b, t in zip(base, alvo)), a


PAL_CAT = ["8F1616", "B8723A", "5E4B3C", "D9A27A", "7A2E2E", "C9B8A6", "3A3533", "E6D3BE", "A39A90"]
ESCUROS = {"8F1616", "5E4B3C", "7A2E2E", "3A3533", "B8723A"}

# ---------- slide 4: categorias mês a mês ----------
cats = CAT["Peças por mês"]
tot_mes = {m: sum(r[m] for r in cats) for m in MESES}
tot_cat = sum(r["Total"] for r in cats)
share = {r["categoria"]: {m: (r[m] / tot_mes[m] if tot_mes[m] else 0) for m in MESES} for r in cats}
grandes = [r for r in cats if r["Total"] >= 100]
ganho = max(grandes, key=lambda r: share[r["categoria"]][ULT] - share[r["categoria"]][MESES[0]])["categoria"]
c1, c2 = cats[0], cats[1]
leitura = (f"{c1['categoria']} e {c2['categoria'].lower()} somam {pct((c1['Total'] + c2['Total']) / tot_cat, 0)} "
           f"das peças. {ganho} vai de {pct(share[ganho][MESES[0]], 0)} das peças em "
           f"{extenso(MESES[0])} para {pct(share[ganho][ULT], 0)} em {extenso(ULT)}.")

s = prs.slides.add_slide(L_CONT)
cabecalho(s)
titulo(s, "Categorias", "mês a mês.", leitura)
cd = CategoryChartData()
cd.categories = [f"{mes_label(m)} · {n(tot_mes[m])}" for m in MESES]
for r in cats:
    cd.add_series(r["categoria"], [r[m] for m in MESES])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Inches(0.45), Inches(2.05), Inches(8.4), Inches(4.85), cd)
gf.name = "Gráfico categorias por mês"
ch = gf.chart
estilo_grafico(ch)
eixo_categorias(ch, tam=12)
sem_eixo_valores(ch)
ch.plots[0].gap_width, ch.plots[0].overlap = 55, 100
for i, (serie, r) in enumerate(zip(ch.series, cats)):
    c = PAL_CAT[i % len(PAL_CAT)]
    pintar(serie, c, contorno=BRANCO)
    for j, m in enumerate(MESES):
        # rótulo só onde cabe (fatia de pelo menos 5,5% da maior coluna)
        t = n(r[m]) if r[m] / max(tot_mes.values()) >= 0.055 else ""
        rotulo_ponto(serie.points[j], t, c=BRANCO if c in ESCUROS else INK, posicao=XL_LABEL_POSITION.CENTER)
texto(s.shapes, 9.3, 2.1, 3.5, 0.3, [([rotulo("Peças no período", c=CINZA, esp=1.5)], {})], nome="Rótulo legenda")
legenda_lista(s, 9.3, 2.5, [(PAL_CAT[i % len(PAL_CAT)], r["categoria"], n(r["Total"]),
                              f"  {pct(r['% do total'], 0)}") for i, r in enumerate(cats)])
rodape(s, 4, TOTAL_PAG, nota=NOTA_MES + " Total de peças do mês ao lado do mês.")

# ---------- slide 5: participação da coleção ----------
PAL_COL = ["8F1616", "B8723A", "C9B8A6", "5E4B3C", "E6D3BE", "A39A90", "3A3533"]
cols = [r for r in PART["% das peças do mês"] if any(r[m] > 0.005 for m in MESES)]
pecas_por = {r["colecao"]: r["Total"] for r in PART["Peças por mês"]}
total_rede = sum(pecas_por.values())
atual = next(r for r in cols if r["colecao"] == COLECAO)


def nome_col(c):
    return "Sem coleção" if c == "(sem coleção)" else nome_colecao(c)


s = prs.slides.add_slide(L_CONT)
cabecalho(s)
titulo(s, "Participação", "da coleção.",
       f"O {COL} passou de {pct(atual[MESES[0]], 0)} das peças da rede em "
       f"{extenso(MESES[0])} para {pct(atual[ULT], 0)} em {extenso(ULT)}.")
cd = CategoryChartData()
cd.categories = [mes_label(m) for m in MESES]
for r in cols:
    cd.add_series(nome_col(r["colecao"]), [r[m] for m in MESES])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED_100, Inches(0.45), Inches(2.05), Inches(8.4), Inches(4.85), cd)
gf.name = "Gráfico participação das coleções"
ch = gf.chart
estilo_grafico(ch)
eixo_categorias(ch, tam=12)
sem_eixo_valores(ch)
ch.plots[0].gap_width, ch.plots[0].overlap = 55, 100
for i, (serie, r) in enumerate(zip(ch.series, cols)):
    c = PAL_COL[i % len(PAL_COL)]
    pintar(serie, c, contorno=BRANCO)
    for j, m in enumerate(MESES):
        t = pct(r[m], 0) if r[m] >= 0.06 else ""
        rotulo_ponto(serie.points[j], t, c=BRANCO if c in ESCUROS else INK, tam=12 if i == 0 else 10,
                     negrito=(i == 0), posicao=XL_LABEL_POSITION.CENTER)
texto(s.shapes, 9.3, 2.0, 3.5, 1.45,
      [([(pct(atual[ULT], 0), {"tam": 54, "negrito": True, "cor": VINHO})], {"linha": 0.9}),
       ([rotulo(f"das peças da rede em {extenso(ULT)}*", c=CINZA, esp=1.5)], {"antes": 4})],
      nome="Destaque participação")
texto(s.shapes, 9.3, 3.6, 3.5, 0.3, [([rotulo("Peças no período", c=CINZA, esp=1.5)], {})], nome="Rótulo legenda")
legenda_lista(s, 9.3, 4.0, [(PAL_COL[i % len(PAL_COL)], nome_col(r["colecao"]), n(pecas_por[r["colecao"]]),
                              f"  {pct(pecas_por[r['colecao']] / total_rede, 0)}") for i, r in enumerate(cols)])
rodape(s, 5, TOTAL_PAG, nota=f"Todas as coleções, rede toda: % das peças líquidas vendidas em cada mês. "
                             f"* {mes_label(ULT, False)} parcial: vendas até {DATA_REF:%d/%m/%Y}.")

# ---------- slide 6: resultado discussão produtos (reservado) ----------
s = prs.slides.add_slide(L_DESTAQUE)
cabecalho(s, c=CREME)
p = retangulo(s.shapes, 0.55, 2.2, 1.9, 0.32, None, linha=(CREME, 1), forma=MSO_SHAPE.ROUNDED_RECTANGLE,
              nome="Pílula em definição")
p.adjustments[0] = 0.5
tfp = p.text_frame
tfp.margin_left = tfp.margin_right = tfp.margin_top = tfp.margin_bottom = 0
tfp.vertical_anchor = MSO_ANCHOR.MIDDLE
tfp.paragraphs[0].alignment = PP_ALIGN.CENTER
rr = tfp.paragraphs[0].add_run()
rr.text = "EM DEFINIÇÃO"
rr.font.name, rr.font.size, rr.font.bold, rr.font.color.rgb = SANS, Pt(10), True, cor(CREME)
rr._r.get_or_add_rPr().set("spc", "200")
texto(s.shapes, 0.55, 2.8, 9, 1.8,
      [([("Resultado discussão", {"tam": 44, "negrito": True, "cor": CREME})], {"linha": 0.95}),
       ([("produtos.", {"tam": 50, "cor": CREME, "fonte": SERIFA, "italico": True})], {"linha": 0.95})],
      nome="Título")
texto(s.shapes, 0.55, 4.85, 7, 0.6,
      [([("Conteúdo a confirmar com a equipe.", {"tam": 16, "cor": CREME})], {})], nome="Texto")
rodape(s, 6, TOTAL_PAG, c=CREME)

# ---------- slide 7: cores ----------
COR_FAMILIA = {"Estampados e mistos": "9C7A5B", "Marrons": "6B4226", "Verdes": "4F6B3A", "Pretos": "141414",
               "Única ou diversas": "C9B8A6", "Azuis": "2F4A6B", "Beges e naturais": "D8C3A5",
               "Brancos e off white": "F4F0E8", "Amarelos": "E0B84A", "Vermelhos e vinhos": "8F1616",
               "Roxos e lilás": "8A6A9A", "Cinzas": "9A9A9A", "Rosas": "D99AA5", "Laranjas": "D9773A"}
fams = [r for r in CORES["Por família de cor"] if r["familia_cor"] != "Sem família" and r["pecas"] > 0]
f1, f2 = fams[0], fams[1]
cor_top = CORES["Por cor do cadastro"][0]
s = prs.slides.add_slide(L_CONT)
cabecalho(s)
titulo(s, "Cores", "mais vendidas.",
       f"{f1['familia_cor']} ({pct(f1['pct_pecas'], 0)}) e {f2['familia_cor']} ({pct(f2['pct_pecas'], 0)}) lideram; "
       f"{cor_top['cor'].capitalize()} é a cor do cadastro mais vendida.")
texto(s.shapes, 0.55, 2.05, 7.5, 0.3, [([rotulo("Por família de cor · peças e % da coleção", c=CINZA, esp=1.5)], {})],
      nome="Rótulo gráfico")
cd = CategoryChartData()
cd.categories = [r["familia_cor"] for r in reversed(fams)]
cd.add_series("Peças", [r["pecas"] for r in reversed(fams)])
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.45), Inches(2.4), Inches(7.7), Inches(4.5), cd)
gf.name = "Gráfico famílias de cor"
ch = gf.chart
estilo_grafico(ch)
eixo_categorias(ch, tam=11)
sem_eixo_valores(ch, maximo=fams[0]["pecas"] * 1.3)
ch.plots[0].gap_width = 45
for j, r in enumerate(reversed(fams)):
    pt = ch.series[0].points[j]
    c = COR_FAMILIA.get(r["familia_cor"], "A39A90")
    pintar(pt, c, contorno="C9BFB3" if c in CLAROS else None)
    rotulo_ponto(pt, f"{n(r['pecas'])}  ·  {pct(r['pct_pecas'])}", c=INK, posicao=XL_LABEL_POSITION.OUTSIDE_END)
texto(s.shapes, 8.75, 2.05, 4.05, 0.3, [([rotulo("Top 10 cores do cadastro", c=CINZA, esp=1.5)], {})],
      nome="Rótulo top cores")
legenda_lista(s, 8.75, 2.45, [(COR_FAMILIA.get(r["familia_cor"], "A39A90"), f"{r['rank']:02d}  {r['cor'].capitalize()}",
                               n(r["pecas"]), f"  {pct(r['pct_pecas'])}")
                              for r in CORES["Por cor do cadastro"][:10]], w=4.05, alt=0.43)
rodape(s, 7, TOTAL_PAG, nota=f"Coleção {COL}, rede toda, {PERIODO}. Família de cor pelo de-para ref/cores.csv; "
                             "Única = cor UNICA no cadastro.")

# ---------- slide 8: tamanhos ----------
LETRAS = ["PP", "P", "M", "G", "GG", "G1"]
tams = TAMS["Por tamanho"]
por_tam = {r["tamanho"]: r for r in tams}
grade = [por_tam[t] for t in LETRAS if t in por_tam]
top2 = sorted(grade, key=lambda r: -r["pecas"])[:2]
destaque = {r["tamanho"] for r in top2}
s = prs.slides.add_slide(L_CONT)
cabecalho(s)
titulo(s, "Tamanhos", "mais vendidos.",
       f"{top2[0]['tamanho']} e {top2[1]['tamanho']} somam {pct(top2[0]['pct_pecas'] + top2[1]['pct_pecas'], 0)} "
       f"das peças da coleção; a grade de PP a GG concentra "
       f"{pct(sum(r['pct_pecas'] for r in grade if r['tamanho'] != 'G1'), 0)}.")
texto(s.shapes, 0.55, 2.05, 5.5, 0.3, [([rotulo("Grade de letras · % das peças da coleção", c=CINZA, esp=1.5)], {})],
      nome="Rótulo gráfico")
cd = CategoryChartData()
cd.categories = [r["tamanho"] for r in grade]
cd.add_series("Peças", [r["pecas"] for r in grade])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.45), Inches(2.4), Inches(5.6), Inches(3.75), cd)
gf.name = "Gráfico tamanhos"
ch = gf.chart
estilo_grafico(ch)
eixo_categorias(ch, tam=13)
sem_eixo_valores(ch, maximo=max(r["pecas"] for r in grade) * 1.22)
ch.plots[0].gap_width = 45
for j, r in enumerate(grade):
    pt = ch.series[0].points[j]
    d = r["tamanho"] in destaque
    pintar(pt, VINHO if d else "D9C7B4")
    rotulo_ponto(pt, pct(r["pct_pecas"], 0), c=VINHO if d else INK, tam=12, negrito=d,
                 posicao=XL_LABEL_POSITION.OUTSIDE_END)
grupos = {}
for r in tams:
    if r["tamanho"] not in LETRAS:
        grupos[r["grupo_tamanho"]] = grupos.get(r["grupo_tamanho"], 0) + r["pecas"]
txt_fora = " · ".join(f"{g}: {n(v)} peças ({pct(v / TOTAL_COLECAO)})" for g, v in grupos.items())
texto(s.shapes, 0.55, 6.3, 5.5, 0.5, [([(f"Fora da grade de letras: {txt_fora}.", {"tam": 10, "cor": CINZA})], {})],
      nome="Nota fora da grade")

# mapa de calor: % de cada tamanho dentro da categoria
tc = [r for r in TAMS["% de cada tamanho na categoria"]
      if r["Peças"] >= 100 and sum(r.get(t, 0) for t in LETRAS[:5]) >= 0.6]
texto(s.shapes, 6.55, 2.05, 6.2, 0.3, [([rotulo("% de cada tamanho na categoria", c=CINZA, esp=1.5)], {})],
      nome="Rótulo tabela")
COLS_T = ["Categoria"] + LETRAS[:5] + ["Outros"]
ALT_T = 0.42
tbl = tabela(s, len(tc) + 1, len(COLS_T), 6.55, 2.45, 6.25, ALT_T, "Tabela tamanhos por categoria")
for j, w in enumerate([1.75] + [0.66] * 5 + [1.2]):
    tbl.columns[j].width = Inches(w)
for j, h in enumerate(COLS_T):
    celula(tbl.cell(0, j), h.upper() if j else "", tam=10, negrito=True, cor_txt=CINZA)
for i, r in enumerate(tc, start=1):
    celula(tbl.cell(i, 0), r["categoria"], tam=11, negrito=True, align=PP_ALIGN.LEFT)
    for j, t in enumerate(LETRAS[:5], start=1):
        fundo, a = mistura(r.get(t, 0))
        celula(tbl.cell(i, j), f"{r.get(t, 0) * 100:.0f}%", cor_txt=BRANCO if a > 0.55 else INK, fundo=fundo)
    celula(tbl.cell(i, 6), f"{(1 - sum(r.get(t, 0) for t in LETRAS[:5])) * 100:.0f}%", cor_txt=CINZA)
texto(s.shapes, 6.55, 2.6 + ALT_T * (len(tc) + 1), 6.25, 0.5,
      [([("Outros = G1, numeração e único. Categorias com 100 peças ou mais vendidas na grade de letras.",
          {"tam": 10, "cor": CINZA})], {})], nome="Nota tabela")
rodape(s, 8, TOTAL_PAG, nota=f"Coleção {COL}, rede toda, {PERIODO}. Peças líquidas (vendas − devoluções).")

# ---------- slide 9: comparativo mensal ----------
meses_c = [r for r in COMP if not str(r["mes"]).startswith("Total")]
total_c = next(r for r in COMP if str(r["mes"]).startswith("Total"))
pri, pen, ult = meses_c[0], meses_c[-2], meses_c[-1]
maior_ticket = max(meses_c, key=lambda r: r["ticket_medio"]) is ult
s = prs.slides.add_slide(L_CONT)
cabecalho(s)
titulo(s, "Comparativo", f"{extenso(MESES[0])} a {extenso(ULT)}.",
       f"{extenso(ULT).capitalize()} tem {'o maior' if maior_ticket else 'um'} ticket médio "
       f"{'do período' if maior_ticket else ''}: {reais(ult['ticket_medio'])}, "
       f"{'+' if ult['var_ticket_medio'] >= 0 else '−'}{pct(abs(ult['var_ticket_medio']), 0)} sobre "
       f"{extenso(pen['mes'])}, com PA de {dec(ult['pa'])}.".replace("  ", " "))


def var_txt(v):
    if v is None:
        return "", CINZA
    return f"{'▲' if v >= 0 else '▼'} {pct(abs(v), 0)}", ("4F6B3A" if v >= 0 else VINHO)


dest = [("Ticket médio", reais, "ticket_medio"), ("PA · peças por atendimento", dec, "pa"),
        ("Valor médio por peça", reais, "valor_medio")]
for k, (rot, fmt, campo) in enumerate(dest):
    x = 0.55 + k * 4.15
    retangulo(s.shapes, x, 2.05, 3.95, 1.45, CREME, nome=f"Card {rot}")
    t_var, c_var = var_txt(ult[campo] / pri[campo] - 1)
    texto(s.shapes, x + 0.25, 2.17, 3.5, 1.25,
          [([rotulo(f"{rot} · {mes_label(ULT)}", c=CINZA, esp=1.5)], {}),
           ([(fmt(ult[campo]), {"tam": 32, "negrito": True, "cor": VINHO})], {"antes": 2}),
           ([(t_var, {"tam": 11, "negrito": True, "cor": c_var}),
             (f"  vs {extenso(MESES[0])} ({fmt(pri[campo])})", {"tam": 11, "cor": CINZA})],
            {"antes": 1})],
          nome=f"Destaque {rot}")

LINHAS = [("Peças", "pecas", n, "var_pecas"),
          ("Peças por dia", "pecas_por_dia", lambda v: dec(v, 1), "var_pecas_por_dia"),
          ("Atendimentos", "atendimentos", n, "var_atendimentos"),
          ("Ticket médio", "ticket_medio", reais, "var_ticket_medio"),
          ("PA", "pa", dec, "var_pa"),
          ("Valor médio", "valor_medio", reais, "var_valor_medio")]
cab = [""] + [mes_label(m) for m in MESES] + ["Total"]
Y_T, ALT_C = 3.8, 0.43
tbl = tabela(s, len(LINHAS) + 1, len(cab), 0.55, Y_T, 12.25, ALT_C, "Tabela comparativo")
for j, w in enumerate([2.1] + [(12.25 - 2.1 - 1.55) / len(MESES)] * len(MESES) + [1.55]):
    tbl.columns[j].width = Inches(w)
for j, h in enumerate(cab):
    celula(tbl.cell(0, j), h.upper(), tam=10, negrito=True, cor_txt=CINZA,
           align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER)
for i, (rot, campo, fmt, campo_var) in enumerate(LINHAS, start=1):
    celula(tbl.cell(i, 0), rot, tam=12, negrito=True, align=PP_ALIGN.LEFT)
    for j, r in enumerate(meses_c, start=1):
        c = tbl.cell(i, j)
        celula(c, fmt(r[campo]), tam=12)
        t_var, c_var = var_txt(r.get(campo_var))
        if t_var:
            run = c.text_frame.paragraphs[0].add_run()
            run.text = f"   {t_var}"
            run.font.name, run.font.size, run.font.bold = SANS, Pt(10), True
            run.font.color.rgb = cor(c_var)
    celula(tbl.cell(i, len(cab) - 1), fmt(total_c[campo]), tam=12, negrito=True, fundo=CREME)
for i in range(1, len(LINHAS) + 2):
    linha_h(s, 0.55, Y_T + ALT_C * i, 12.25, c="D9D2C8" if i in (1, len(LINHAS) + 1) else "EEE8E0")
rodape(s, 9, TOTAL_PAG, nota=(f"Atendimentos com peça da coleção. Ticket = faturamento ÷ atendimentos; "
                              f"PA = peças ÷ atendimentos. ▲▼ vs mês anterior. * Parcial até {DATA_REF:%d/%m}."))

# ---------- slide 10: galeria de fotos (modelo para duplicar) ----------
# sem número de página: o slide é feito para ser copiado para qualquer ponto da apresentação
s = prs.slides.add_slide(L_GAL)
cabecalho(s)
titulo(s, "Título", "do slide.", "Legenda opcional: o que as fotos mostram.")
for i, (nome, x, y, w, h) in enumerate(GALERIA):
    s.placeholders[21 + i].name = nome
    fundo = retangulo(s.shapes, x, y, w, h, FOTO_BG, nome=f"Fundo da {nome.lower()}")
    tf = fundo.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER
    r = tf.paragraphs[0].add_run()
    r.text = "FOTO"
    r.font.name, r.font.size, r.font.color.rgb = SANS, Pt(10), cor(CINZA_CLARO)
    r._r.get_or_add_rPr().set("spc", "250")
    para_tras(fundo)

# ---------- slide 11: encerramento ----------
s = prs.slides.add_slide(L_FIM)
linha = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(1.0), 0, Inches(1.0), Inches(SH))
linha.line.color.rgb, linha.line.width = cor("4A4644"), Pt(0.75)
linha.name = "Linha vertical"
texto(s.shapes, 0.55 - 2.4, SH / 2 - 0.13, 4.9, 0.26,
      [([rotulo(f"Karamello Rio · {COL}", tam=10, c=CREME)], {"align": PP_ALIGN.CENTER})],
      nome="Marca vertical", rot=270)
texto(s.shapes, 1.45, 0.62, 8, 0.25, [([rotulo(f"Status comercial · {DATA_REF:%d/%m/%Y}", c=CREME)], {})],
      nome="Rótulo")
texto(s.shapes, 1.45, 2.7, 10, 2.0,
      [([("OBRIGADA", {"tam": 66, "negrito": True, "cor": CREME, "esp": 4})], {}),
       ([("Karamello ", {"tam": 22, "cor": CREME}),
         ("Rio.", {"tam": 26, "cor": CREME, "fonte": SERIFA, "italico": True})], {"antes": 6})],
      nome="Título")

saida = Path(args.saida) if args.saida else ENTRADA / f"status_comercial_{DATA_REF:%Y-%m-%d}.pptx"
prs.save(saida)
print(f"PowerPoint: {saida}")
