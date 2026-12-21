"""PDF dos relatórios Excel da camada gold (ranking mensal e cobertura de estoque).

Lê o XLSX já gerado em data/gold/<relatório>/, prepara uma CÓPIA temporária para impressão (só as abas
configuradas, filtros, A4 paisagem, larguras, bordas, cabeçalho/rodapé) e converte com o
LibreOffice em modo headless. O XLSX original nunca é alterado.

Controle por relatorios_pdf.yaml (versionado). Com "ativo: false" não faz nada.
O caminho do LibreOffice pode ser informado na chave "soffice" do config.yaml local.

Uso:
    python pdf_relatorios.py                 # gera os relatórios ativos na configuração
    python pdf_relatorios.py --so ranking    # só um relatório (precisa estar ativo)
    python run_pipeline.py --so pdf          # mesma coisa, pelo orquestrador

Saída: na pasta do próprio relatório, ao lado do XLSX de origem
(ex.: data/gold/cobertura/cobertura_estoque_AAAA-MM-DD.pdf; sobrescreve no mesmo dia). A chave opcional
"pasta_saida" do relatorios_pdf.yaml força outra pasta para todos.
Código de saída: 0 = ok (ou desligado), 1 = algum relatório falhou.
"""
import argparse
import datetime as dt
import operator
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import yaml
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.pagebreak import Break, RowBreak

RAIZ = Path(__file__).resolve().parent
CONFIG_PDF = RAIZ / "relatorios_pdf.yaml"
CONFIG_LOCAL = RAIZ / "config.yaml"
GOLD = RAIZ / "data" / "gold"            # o "arquivo" de cada relatório é relativo a esta pasta

LINHA_CAB = 3            # cabeçalho da tabela no layout do gold.py (linhas 1-2: nota e legenda)
LARGURA_MAX = 45         # largura automática máxima, igual ao gold.py
TIMEOUT_S = 120
# Onde procurar quando o soffice não está no PATH (o Agendador do Windows e alguns terminais/lançadores do
# Linux rodam com um PATH reduzido). Caminhos que não existem no sistema são simplesmente ignorados.
CAMINHOS_SOFFICE = [
    Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
    Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
    Path("/usr/bin/soffice"),
    Path("/usr/local/bin/soffice"),
    Path("/usr/lib/libreoffice/program/soffice"),
    Path("/opt/libreoffice/program/soffice"),
    Path("/snap/bin/libreoffice"),
    Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
]
OPERADORES = {">": operator.gt, ">=": operator.ge, "<": operator.lt, "<=": operator.le,
              "==": operator.eq, "!=": operator.ne}
ALINHAMENTOS = {"esquerda": "left", "centro": "center", "direita": "right"}

PADRAO_RELATORIO = {
    "ativo": True, "abas": None, "titulo": None, "fonte_pt": 10, "repetir_linhas": "1:3",
    "bordas": {"ativo": True, "estilo": "thin", "cor": "BFBFBF"}, "filtros": [], "colunas": {},
    "quebra_pagina_por": None,     # nome de coluna: nova página sempre que o valor dela muda (ex.: Loja)
}


class ErroPDF(Exception):
    """Falha esperada (configuração, LibreOffice, arquivo travado): vira mensagem curta no log."""


# ---------------------------------------------------------------------
# Configuração
# ---------------------------------------------------------------------
def carregar_config(caminho: Path = CONFIG_PDF) -> dict:
    """Lê relatorios_pdf.yaml. Arquivo ausente ou vazio = desligado."""
    if not Path(caminho).exists():
        return {"ativo": False, "pasta_saida": None, "relatorios": {}}
    with open(caminho, encoding="utf-8") as f:
        cfg = yaml.safe_load(f) or {}
    if not isinstance(cfg, dict):
        raise ErroPDF(f"{caminho}: o arquivo deve ser um mapa YAML (chave: valor)")
    rels = cfg.get("relatorios") or {}
    return {
        "ativo": bool(cfg.get("ativo", False)),
        "pasta_saida": cfg.get("pasta_saida") or None,     # None = ao lado do XLSX de origem
        "relatorios": {nome: config_relatorio(nome, r or {}) for nome, r in rels.items()},
    }


def config_relatorio(nome: str, r: dict) -> dict:
    """Completa a configuração de um relatório com os padrões e valida o essencial."""
    cfg = {**PADRAO_RELATORIO, **r}
    cfg["bordas"] = {**PADRAO_RELATORIO["bordas"], **(r.get("bordas") or {})}
    cfg["filtros"] = r.get("filtros") or []
    cfg["colunas"] = r.get("colunas") or {}
    cfg["nome_pdf"] = r.get("nome_pdf") or nome
    if cfg["ativo"] and not r.get("arquivo"):
        raise ErroPDF(f"relatório '{nome}': falta a chave 'arquivo'")
    for f in cfg["filtros"]:
        if not isinstance(f, dict) or "coluna" not in f or "valor" not in f:
            raise ErroPDF(f"relatório '{nome}': filtro inválido {f!r} (use coluna, operador, valor)")
        if f.get("operador", "==") not in OPERADORES:
            raise ErroPDF(f"relatório '{nome}': operador '{f.get('operador')}' não suportado "
                          f"(use {', '.join(OPERADORES)})")
    return cfg


def relatorios_a_gerar(cfg: dict, so: list[str] | None = None) -> list[str]:
    if not cfg["ativo"]:
        return []
    nomes = [n for n, r in cfg["relatorios"].items() if r["ativo"]]
    if so:
        desconhecidos = [n for n in so if n not in cfg["relatorios"]]
        if desconhecidos:
            raise ErroPDF(f"relatório(s) não configurado(s): {', '.join(desconhecidos)}")
        nomes = [n for n in nomes if n in so]
    return nomes


def _rel(caminho: Path) -> str:
    try:
        return Path(caminho).resolve().relative_to(RAIZ).as_posix()
    except ValueError:
        return str(caminho)


def nome_arquivo_pdf(nome_pdf: str, data: dt.date) -> str:
    return f"{nome_pdf}_{data:%Y-%m-%d}.pdf"


# ---------------------------------------------------------------------
# LibreOffice
# ---------------------------------------------------------------------
def localizar_soffice(config_local: Path = CONFIG_LOCAL) -> Path:
    """config.yaml (chave soffice) -> PATH -> caminhos padrão (Windows, Linux e macOS)."""
    if Path(config_local).exists():
        with open(config_local, encoding="utf-8") as f:
            local = yaml.safe_load(f) or {}
        if local.get("soffice"):
            p = Path(local["soffice"])
            if p.is_file():
                return p
            raise ErroPDF(f"o 'soffice' informado no config.yaml não existe: {p}")
    achado = shutil.which("soffice")
    if achado:
        return Path(achado)
    for p in CAMINHOS_SOFFICE:
        if p.is_file():
            return p
    raise ErroPDF("LibreOffice (soffice) não encontrado no PATH nem nos caminhos padrão. Instale o LibreOffice "
                  "ou informe o caminho na chave 'soffice' do config.yaml (ex.: "
                  "C:\\Program Files\\LibreOffice\\program\\soffice.exe ou /usr/bin/soffice)")


PATH_SISTEMA = ["/usr/local/bin", "/usr/bin", "/bin", "/usr/sbin", "/sbin"]


def ambiente_soffice() -> dict:
    """Ambiente para chamar o LibreOffice. No Linux/macOS o soffice é um script de shell que usa dirname, sed,
    grep etc.: com um PATH reduzido (Agendador, lançadores), garante os diretórios padrão do sistema."""
    env = dict(os.environ)
    if os.name != "nt":
        atual = [d for d in env.get("PATH", "").split(os.pathsep) if d]
        env["PATH"] = os.pathsep.join(atual + [d for d in PATH_SISTEMA if d not in atual])
    return env


def converter_pdf(soffice: Path, xlsx: Path, pasta: Path, timeout: int = TIMEOUT_S) -> Path:
    """Converte com um perfil de usuário isolado (funciona mesmo com o LibreOffice já aberto)."""
    perfil = (pasta / "perfil").resolve().as_uri()
    cmd = [str(soffice), "--headless", "--norestore", "--nologo", f"-env:UserInstallation={perfil}",
           "--convert-to", "pdf", "--outdir", str(pasta), str(xlsx)]
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout,
                              encoding="utf-8", errors="replace", env=ambiente_soffice())
    except subprocess.TimeoutExpired:
        raise ErroPDF(f"o LibreOffice não terminou a conversão em {timeout}s") from None
    pdf = pasta / (xlsx.stem + ".pdf")
    if not pdf.is_file() or pdf.stat().st_size == 0:
        detalhe = " | ".join(x.strip() for x in (proc.stderr or proc.stdout or "").splitlines() if x.strip())
        detalhe = detalhe if len(detalhe) <= 300 else detalhe[:297] + "..."     # uma linha só no log
        raise ErroPDF(f"o LibreOffice não gerou o PDF (código {proc.returncode}). {detalhe}".strip())
    with open(pdf, "rb") as f:
        if f.read(4) != b"%PDF":
            raise ErroPDF(f"o arquivo gerado não é um PDF válido: {pdf.name}")
    return pdf


def publicar(pdf_tmp: Path, destino: Path) -> None:
    """Grava em .tmp ao lado do destino e renomeia (troca atômica)."""
    destino.parent.mkdir(parents=True, exist_ok=True)
    tmp = destino.with_name(destino.name + ".tmp")
    try:
        shutil.copyfile(pdf_tmp, tmp)
        os.replace(tmp, destino)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        # sem a palavra "PermissionError" para o run_pipeline não somar a dica de planilha aberta no Excel
        raise ErroPDF(f"sem permissão para gravar {destino}: o PDF deve estar aberto em um leitor. "
                      "Feche o PDF e rode de novo com: run_pipeline.bat --so pdf") from None


# ---------------------------------------------------------------------
# Preparação da cópia (openpyxl)
# ---------------------------------------------------------------------
def mapa_cabecalho(ws) -> dict[str, int]:
    """{nome do cabeçalho da linha 3: número da coluna}."""
    return {str(c.value).strip(): c.column for c in ws[LINHA_CAB] if c.value is not None}


def ultima_coluna(ws) -> int:
    return max(mapa_cabecalho(ws).values(), default=0)


def _atende(valor, op: str, alvo) -> bool:
    if valor is None:
        return False
    try:
        return bool(OPERADORES[op](valor, alvo))
    except TypeError:          # ex.: texto comparado com número -> não atende
        return False


def aplicar_filtros(ws, filtros: list[dict]) -> int:
    """Apaga (de baixo para cima) as linhas de dados que não atendem a todos os filtros.
    Idempotente. Devolve quantas linhas foram apagadas."""
    if not filtros:
        return 0
    cab = mapa_cabecalho(ws)
    regras = []
    for f in filtros:
        col = str(f["coluna"]).strip()
        if col not in cab:
            raise ErroPDF(f"aba '{ws.title}': coluna do filtro '{col}' não existe no cabeçalho "
                          f"(colunas: {', '.join(cab)})")
        regras.append((cab[col], f.get("operador", "=="), f["valor"]))
    apagar = [i for i in range(LINHA_CAB + 1, ws.max_row + 1)
              if not all(_atende(ws.cell(i, c).value, op, v) for c, op, v in regras)]
    # agrupa linhas consecutivas e apaga de baixo para cima (não desloca as que faltam apagar)
    blocos = []
    for i in apagar:
        if blocos and blocos[-1][0] + blocos[-1][1] == i:
            blocos[-1][1] += 1
        else:
            blocos.append([i, 1])
    for ini, qtd in reversed(blocos):
        ws.delete_rows(ini, qtd)
    return len(apagar)


def aplicar_quebras(ws, coluna: str | None) -> int:
    """Quebra de página manual antes de cada linha em que o valor de `coluna` muda (ex.: uma loja por
    página). Devolve quantas quebras foram postas. Sem coluna, não faz nada."""
    if not coluna:
        return 0
    cab = mapa_cabecalho(ws)
    if coluna not in cab:
        raise ErroPDF(f"aba '{ws.title}': coluna da quebra de página '{coluna}' não existe no cabeçalho "
                      f"(colunas: {', '.join(cab)})")
    col = cab[coluna]
    ws.row_breaks = RowBreak()
    ultima = LINHA_CAB + linhas_de_dados(ws)
    for i in range(LINHA_CAB + 2, ultima + 1):
        if ws.cell(i, col).value != ws.cell(i - 1, col).value:
            ws.row_breaks.append(Break(id=i - 1))      # quebra depois da linha i - 1
    return len(ws.row_breaks.brk)


def linhas_de_dados(ws) -> int:
    """Quantidade de linhas de dados (abaixo do cabeçalho) com algum valor."""
    n = 0
    for i in range(LINHA_CAB + 1, ws.max_row + 1):
        if any(c.value is not None for c in ws[i]):
            n = i - LINHA_CAB
    return n


def _alinhamento_padrao(ws, col: int, ultima: int) -> str:
    valores = [ws.cell(i, col).value for i in range(LINHA_CAB + 1, ultima + 1)]
    valores = [v for v in valores if v is not None]
    if valores and all(isinstance(v, (dt.date, dt.datetime)) for v in valores):
        return "center"
    if valores and all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in valores):
        return "right"
    return "left"


def _escapar(texto: str) -> str:
    return texto.replace("&", "&&")   # & é código de campo no cabeçalho/rodapé


def aplicar_layout(ws, cfg: dict, gerado_em: dt.datetime, avisos: list[str]) -> None:
    """Seção 6 do escopo: página, fontes, larguras, alinhamento, bordas, cabeçalho/rodapé."""
    ncol = ultima_coluna(ws)
    ultima = LINHA_CAB + linhas_de_dados(ws)
    pt = cfg["fonte_pt"]

    # página
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins = PageMargins(left=0.4, right=0.4, top=0.8, bottom=0.8, header=0.35, footer=0.35)
    if cfg["repetir_linhas"]:
        ws.print_title_rows = cfg["repetir_linhas"]
    ws.print_area = f"A1:{get_column_letter(ncol)}{ultima}"
    ws.print_options.horizontalCentered = True
    ws.freeze_panes = None
    ws.auto_filter.ref = None
    titulo = cfg["titulo"] or ""
    ws.oddHeader.left.text = _escapar(titulo)
    ws.oddHeader.right.text = f"Gerado em {gerado_em:%d/%m/%Y %H:%M}"   # &D sai em formato americano
    ws.oddFooter.center.text = "Página &P de &N"
    for h in (ws.oddHeader.left, ws.oddHeader.right, ws.oddFooter.center):
        h.font, h.size = "Arial", 9

    # nota (A1) e legenda (A2)
    ws["A1"].font = Font(name="Arial", size=pt, italic=True, color="666666")
    if ws["A2"].value is not None:
        ws["A2"].font = Font(name="Arial", size=pt - 1, italic=True, color="666666")

    # colunas
    cab = {v: k for k, v in mapa_cabecalho(ws).items()}
    lado = Side(style=cfg["bordas"]["estilo"], color=str(cfg["bordas"]["cor"]))
    borda = Border(left=lado, right=lado, top=lado, bottom=lado) if cfg["bordas"]["ativo"] else None
    for col in range(1, ncol + 1):
        nome = cab.get(col)
        opc = cfg["colunas"].get(nome)
        opc = {"largura": opc} if isinstance(opc, (int, float)) else (opc or {})
        letra = get_column_letter(col)
        if opc.get("largura"):
            ws.column_dimensions[letra].width = opc["largura"]
        else:
            larg = max(len(str(ws.cell(i, col).value or "")) for i in range(LINHA_CAB, ultima + 1)) + 2
            ws.column_dimensions[letra].width = min(max(larg, 8), LARGURA_MAX)
            avisos.append(f"aba '{ws.title}': coluna '{nome}' sem largura configurada; "
                          f"usada largura automática {ws.column_dimensions[letra].width:.0f}")
        horiz = ALINHAMENTOS.get(opc.get("alinhamento"), None) or _alinhamento_padrao(ws, col, ultima)
        quebra = bool(opc.get("quebrar_linha"))

        c = ws.cell(LINHA_CAB, col)
        c.font = Font(name="Arial", size=pt, bold=True, color=c.font.color)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if borda:
            c.border = borda
        for i in range(LINHA_CAB + 1, ultima + 1):
            c = ws.cell(i, col)
            c.font = Font(name="Arial", size=pt, bold=c.font.b, italic=c.font.i, color=c.font.color)
            c.alignment = Alignment(horizontal=horiz, vertical="center", wrap_text=quebra,
                                    indent=1 if horiz == "left" else 0)
            if borda:
                c.border = borda
    ws.row_dimensions[LINHA_CAB].height = 40
    for i in range(LINHA_CAB + 1, ultima + 1):      # altura automática nas linhas de dados
        ws.row_dimensions[i].height = None


def preparar_copia(origem: Path, destino: Path, cfg: dict, gerado_em: dt.datetime,
                   avisos: list[str]) -> int:
    """Copia o XLSX, deixa só as abas configuradas, filtra e formata para impressão.
    Devolve o total de linhas de dados que ficaram (0 = nada para imprimir)."""
    shutil.copyfile(origem, destino)          # o original não é aberto para escrita
    wb = load_workbook(destino)
    abas = cfg["abas"] or wb.sheetnames
    faltando = [a for a in abas if a not in wb.sheetnames]
    if faltando:
        raise ErroPDF(f"{origem.name}: aba(s) inexistente(s): {', '.join(faltando)} "
                      f"(abas no arquivo: {', '.join(wb.sheetnames)})")
    for nome in list(wb.sheetnames):
        if nome not in abas:
            del wb[nome]
    wb.active = 0
    total = 0
    for nome in abas:
        ws = wb[nome]
        removidas = aplicar_filtros(ws, cfg["filtros"])
        if removidas:
            avisos.append(f"aba '{nome}': {removidas} linha(s) removida(s) pelos filtros do PDF")
        n = linhas_de_dados(ws)
        total += n
        aplicar_quebras(ws, cfg["quebra_pagina_por"])
        aplicar_layout(ws, cfg, gerado_em, avisos)
    wb.save(destino)
    return total


# ---------------------------------------------------------------------
# Orquestração
# ---------------------------------------------------------------------
def gerar_relatorio(nome: str, cfg_rel: dict, pasta_saida: Path | None, soffice: Path | None = None,
                    agora: dt.datetime | None = None, pasta_gold: Path = GOLD) -> Path | None:
    """Gera um PDF. Devolve o caminho, ou None se a tabela ficou vazia depois dos filtros.
    pasta_saida None = mesma pasta do XLSX de origem."""
    agora = agora or dt.datetime.now()
    origem = pasta_gold / cfg_rel["arquivo"]
    if not origem.is_file():
        raise ErroPDF(f"arquivo de origem não encontrado: {origem} (rode o gold.py antes)")
    soffice = soffice or localizar_soffice()
    with tempfile.TemporaryDirectory(prefix="karamello_pdf_") as tmp:
        tmp = Path(tmp)
        copia = tmp / f"{cfg_rel['nome_pdf']}.xlsx"
        avisos: list[str] = []
        linhas = preparar_copia(origem, copia, cfg_rel, agora, avisos)
        for a in avisos:
            print(f"  aviso: {a}")
        if linhas == 0:
            print(f"  AVISO: '{nome}' ficou sem linhas depois dos filtros; PDF não gerado.")
            return None
        pdf_tmp = converter_pdf(soffice, copia, tmp)
        destino = (pasta_saida or origem.parent) / nome_arquivo_pdf(cfg_rel["nome_pdf"], agora.date())
        publicar(pdf_tmp, destino)
    print(f"gravado: {_rel(destino)} ({linhas} linhas, {destino.stat().st_size / 1024:.0f} KB)")
    return destino


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--so", nargs="+", metavar="RELATORIO", help="gera só estes relatórios")
    ap.add_argument("--config", type=Path, default=CONFIG_PDF, help="arquivo de configuração")
    args = ap.parse_args(argv)
    try:
        cfg = carregar_config(args.config)
        nomes = relatorios_a_gerar(cfg, args.so)
    except ErroPDF as e:
        print(f"ERRO na configuração dos PDFs: {e}")
        return 1
    if not cfg["ativo"]:
        print(f"PDF desligado ({args.config.name}: ativo: false). Nada a fazer.")
        return 0
    if not nomes:
        print("Nenhum relatório PDF ativo. Nada a fazer.")
        return 0

    pasta_saida = Path(cfg["pasta_saida"]) if cfg["pasta_saida"] else None
    if pasta_saida and not pasta_saida.is_absolute():
        pasta_saida = RAIZ / pasta_saida
    falhas = []
    try:
        soffice = localizar_soffice()
    except ErroPDF as e:
        print(f"ERRO: {e}")
        return 1
    for nome in nomes:
        try:
            gerar_relatorio(nome, cfg["relatorios"][nome], pasta_saida, soffice)
        except ErroPDF as e:
            print(f"  ERRO no PDF '{nome}': {e}")
            falhas.append(nome)
        except Exception as e:  # noqa: BLE001 - qualquer falha vira mensagem; o XLSX não é tocado
            print(f"  ERRO inesperado no PDF '{nome}': {e!r}")
            falhas.append(nome)
    return 1 if falhas else 0


if __name__ == "__main__":
    sys.exit(main())
