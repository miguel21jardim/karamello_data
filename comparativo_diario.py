"""Comparativo diário de vendas: mês atual x mesmo mês do ano anterior.

Para cada dia do mês: valor e peças vendidos, acumulado do mês até o dia e os mesmos números no mesmo dia do
ano anterior, com a variação. A comparação é pela data do calendário (1/12 com 1/12), não pelo dia da semana:
o Natal cai sempre no dia 25. O dia da semana dos dois anos aparece ao lado, para dar contexto.

Regras:
- Venda líquida = vendas − devoluções − trocas, como nos outros relatórios e no Microvix (fato_vendas já traz
  devolução e troca negativas, valor = total da linha).
- Rede inteira: todas as lojas, Matriz/e-commerce incluída.
- Ano atual: data/curated/fato_vendas.parquet (Microvix).
- Ano anterior: fato_vendas, se ela cobre o mês inteiro; se não cobre (o Microvix começou em 01/07/2026),
  a extração de vendas do sistema antigo (Alterdata), data/raw/import/extracao_vendas.xlsx: uma linha por
  item, colunas VEN_*. Regras da leitura:
    - data = VEN_DATA, peças = VEN_QUANTIDADE, valor = VEN_LIQUIDO (com o desconto do cupom rateado, como o
      valor da fato_vendas);
    - VEN_NATUREZA 41 = venda (soma), 21 = devolução/troca (subtrai: lá peças e valor vêm sempre positivos);
      outra natureza é ignorada com aviso;
    - fora a filial 05 (Atacado), que não existe no Microvix;
    - fora os lançamentos de acerto: linha com valor por peça acima de 3x o VEN_PRECO_TABELA (ex.: 7 linhas
      de 1 peça e R$ 10-58 mil em 30-31/12/2025). O total descartado aparece no aviso e no rodapé.
  O xlsx leva ~30 s para abrir, então a primeira leitura grava uma cópia em
  data/curated/alterdata_<nome do arquivo>.parquet, refeita só quando o xlsx for mais novo.
  Sem o arquivo, o relatório sai com o ano anterior em branco.
- Por loja: um segundo arquivo, comparativo_diario_lojas_*, com uma aba (uma página do PDF) por loja do
  dim_loja, mesmas regras. A Matriz inclui o e-commerce. No Microvix a loja vem do cnpj da venda; no
  Alterdata, da filial, ligada à loja pelo CNPJ do cadastro de filiais (data/raw/import/extracao_filial.xlsx,
  FIL_CODIGO -> FIL_CGC = cnpj do dim_loja; a filial 23 E-commerce tem o CNPJ da Matriz). Venda de filial
  ou cnpj sem loja entra só na rede, com aviso. Sem o cadastro de filiais, as lojas saem sem o ano anterior.
- Dados até o dia anterior (dia fechado): o pipeline roda de manhã, então o dia de hoje fica de fora.
  O mês comparado é o desse último dia (em 1º de janeiro sai o dezembro fechado). Se a fato_vendas parar
  antes de ontem (extração atrasada), o relatório vai até onde ela tem dados e avisa.
- Saída em Excel e PDF (o PDF usa o LibreOffice, como o pdf_relatorios.py). Se o PDF falhar, o Excel fica
  gravado e o script termina com código 1.
- Roda todo dia como etapa "comparativo" do run_pipeline.py.

Uso:
    python comparativo_diario.py                      # até ontem, mês de ontem
    python comparativo_diario.py --mes 2026-11        # um mês fechado
    python comparativo_diario.py --ate 2026-12-04     # outro dia de corte (hoje = dia parcial)
    python comparativo_diario.py --sem-pdf
    python comparativo_diario.py --legado outro_arquivo.xlsx   # outra extração do Alterdata (mesmas colunas)
    python comparativo_diario.py --filiais outro_cadastro.xlsx # outro cadastro de filiais do Alterdata
Saída (mês comparado _ último dia com dados), em data/gold/comparativo_diario/:
    comparativo_diario_AAAA-MM_AAAA-MM-DD.xlsx e .pdf          rede inteira, uma página
    comparativo_diario_lojas_AAAA-MM_AAAA-MM-DD.xlsx e .pdf    uma página por loja
"""
import argparse
import calendar
import datetime as dt
import sys
import tempfile
from pathlib import Path

import duckdb
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from caminhos import CURATED as CUR
from caminhos import GOLD, RAW, relativo

ALTERDATA = RAW / "import" / "extracao_vendas.xlsx"   # vendas do sistema antigo
FILIAIS = RAW / "import" / "extracao_filial.xlsx"     # cadastro de filiais do sistema antigo (de-para p/ loja)
SAIDA = GOLD / "comparativo_diario"

MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro",
         "outubro", "novembro", "dezembro"]
DIAS_SEM = ["seg", "ter", "qua", "qui", "sex", "sáb", "dom"]

# Alterdata: colunas usadas, sinal de cada natureza e o que fica de fora
COLS_ALTERDATA = ["VEN_DATA", "VEN_FILIAL", "VEN_NATUREZA", "VEN_QUANTIDADE", "VEN_LIQUIDO", "VEN_PRECO_TABELA"]
NATUREZAS = {"41": 1, "21": -1}             # 41 venda, 21 devolução/troca
FILIAIS_FORA = {"05": "Atacado"}            # não existe no Microvix
LIMITE_ACERTO = 3                           # valor por peça acima de 3x o preço de tabela = acerto, não venda


# ---------- leitura ----------
def vendas_microvix(con, ini: dt.date, fim: dt.date, por_loja: bool = False) -> pd.DataFrame:
    """Valor e peças líquidos por dia (e por cnpj, com por_loja), entre ini e fim (inclusive)."""
    chave = "data, cnpj" if por_loja else "data"
    df = con.execute(f"""
        select {chave}, sum(quantidade) as pecas, sum(valor_liquido) as valor
        from fato_vendas where data between ? and ? group by {chave} order by {chave}
    """, [ini, fim]).df()
    df["data"] = pd.to_datetime(df["data"]).dt.date
    return df


def ler_filiais(arquivo: Path) -> dict[str, str]:
    """Cadastro de filiais do Alterdata: {código da filial "06": cnpj só com dígitos}."""
    bruto = pd.read_excel(arquivo, dtype=str)
    faltando = [c for c in ("FIL_CODIGO", "FIL_CGC") if c not in bruto.columns]
    if faltando:
        raise ValueError(f"{arquivo.name}: faltam as colunas {faltando}")
    bruto = bruto.dropna(subset=["FIL_CODIGO", "FIL_CGC"])
    cnpj = bruto["FIL_CGC"].str.replace(r"\D", "", regex=True).str.zfill(14)
    return dict(zip(bruto["FIL_CODIGO"].str.strip().str.zfill(2), cnpj))


def lojas_alterdata(por_filial: pd.DataFrame, de_para: dict[str, str], cnpjs: set[str]):
    """Vendas do Alterdata por data/filial -> por data/cnpj da loja.

    Filial sem CNPJ no cadastro, ou com CNPJ que não é de loja do dim_loja, fica de fora (só conta na rede).
    Devolve (DataFrame data/cnpj/pecas/valor, lista de avisos).
    """
    df = por_filial.assign(cnpj=por_filial["filial"].map(de_para))
    sem = df[~df["cnpj"].isin(cnpjs)]
    avisos = [f"filial {f} do Alterdata sem loja no Microvix ({_rs(g['valor'].sum())}): conta só na rede"
              for f, g in sem.groupby("filial")]
    df = df[df["cnpj"].isin(cnpjs)]
    return df.groupby(["data", "cnpj"], as_index=False)[["pecas", "valor"]].sum(), avisos


def ler_alterdata(arquivo: Path, cache: Path | None = None) -> pd.DataFrame:
    """Itens da extração de vendas do Alterdata: data, filial, natureza, quantidade, liquido, preco_tabela.

    Com cache, usa o parquet se ele for mais novo que o xlsx; senão lê o xlsx e grava o parquet.
    """
    if cache is not None and cache.exists() and cache.stat().st_mtime >= arquivo.stat().st_mtime:
        return pd.read_parquet(cache)
    bruto = pd.read_excel(arquivo, dtype={"VEN_FILIAL": str, "VEN_NATUREZA": str})
    faltando = [c for c in COLS_ALTERDATA if c not in bruto.columns]
    if faltando:
        raise ValueError(f"{arquivo.name}: faltam as colunas {faltando} (tem: {list(bruto.columns)[:20]})")
    itens = pd.DataFrame({
        "data": pd.to_datetime(bruto["VEN_DATA"], errors="coerce").dt.date,
        # o Excel pode trazer o código como número ("5") ou texto ("05")
        "filial": bruto["VEN_FILIAL"].astype(str).str.strip().str.zfill(2),
        "natureza": bruto["VEN_NATUREZA"].astype(str).str.strip(),
        "quantidade": pd.to_numeric(bruto["VEN_QUANTIDADE"], errors="coerce").fillna(0.0).astype(float),
        "liquido": pd.to_numeric(bruto["VEN_LIQUIDO"], errors="coerce").fillna(0.0).astype(float),
        "preco_tabela": pd.to_numeric(bruto["VEN_PRECO_TABELA"], errors="coerce").astype(float),
    }).dropna(subset=["data"])
    if cache is not None:
        try:
            cache.parent.mkdir(parents=True, exist_ok=True)
            itens.to_parquet(cache, index=False)
        except OSError as e:        # sem permissão etc.: segue sem cache
            print(f"AVISO: não consegui gravar o cache {cache}: {e}")
    return itens


def vendas_alterdata(itens: pd.DataFrame, ini: dt.date, fim: dt.date, por_filial: bool = False):
    """Valor e peças líquidos por dia (e por filial, com por_filial), entre ini e fim, com as regras do
    Alterdata (ver docstring do módulo).

    Devolve (DataFrame data[/filial]/pecas/valor, lista de avisos, dict com o que foi descartado).
    """
    avisos = []
    df = itens[(itens["data"] >= ini) & (itens["data"] <= fim)]

    sinal = df["natureza"].map(NATUREZAS)
    outras = df[sinal.isna()]
    if len(outras):
        avisos.append(f"{len(outras)} linha(s) com natureza desconhecida ignoradas: "
                      f"{sorted(outras['natureza'].unique())}")
    df = df.assign(sinal=sinal).dropna(subset=["sinal"])

    fora = df["filial"].isin(FILIAIS_FORA)
    descarte = {"filiais": {FILIAIS_FORA[f]: (len(g), float((g["liquido"] * g["sinal"]).sum()))
                            for f, g in df[fora].groupby("filial")}}
    df = df[~fora]

    unit = df["liquido"] / df["quantidade"].where(df["quantidade"] != 0)
    acerto = (df["preco_tabela"] > 0) & (unit > LIMITE_ACERTO * df["preco_tabela"])
    ac = df[acerto]
    descarte["acertos"] = (len(ac), float((ac["liquido"] * ac["sinal"]).sum()))
    if len(ac):
        avisos.append(f"{len(ac)} lançamento(s) de acerto descartados (valor por peça acima de "
                      f"{LIMITE_ACERTO}x o preço de tabela), somando {_rs(descarte['acertos'][1])}: "
                      + ", ".join(f"{d:%d/%m/%Y}" for d in sorted(ac["data"].unique())))
    df = df[~acerto]

    dia = (df.assign(pecas=df["quantidade"] * df["sinal"], valor=df["liquido"] * df["sinal"])
           .groupby(["data", "filial"] if por_filial else "data", as_index=False)[["pecas", "valor"]].sum())
    return dia, avisos, descarte


# ---------- cálculo ----------
def montar_tabela(atual: pd.DataFrame, anterior: pd.DataFrame | None, ano: int, mes: int,
                  data_ref: dt.date) -> pd.DataFrame:
    """Uma linha por dia do mês com o dia, o acumulado e as variações.

    atual/anterior: data, pecas, valor por dia (dias sem venda podem faltar). O ano atual só tem números até
    data_ref; depois fica vazio. O ano anterior (se houver) vai até o fim do mês. Em 29/02 sem par, o ano
    anterior fica vazio.
    """
    ultimo = calendar.monthrange(ano, mes)[1]
    linhas = []
    a = {r.data: r for r in atual.itertuples()}
    b = {r.data: r for r in anterior.itertuples()} if anterior is not None else None
    ac_v = ac_p = an_v = an_p = 0.0
    for d in range(1, ultimo + 1):
        dia = dt.date(ano, mes, d)
        try:
            dia_ant = dt.date(ano - 1, mes, d)
        except ValueError:          # 29/02
            dia_ant = None
        lin = {"data": dia, "dia_sem": DIAS_SEM[dia.weekday()],
               "data_ant": dia_ant, "dia_sem_ant": DIAS_SEM[dia_ant.weekday()] if dia_ant else None}
        if dia <= data_ref:
            r = a.get(dia)
            v, p = (float(r.valor), float(r.pecas)) if r else (0.0, 0.0)
            ac_v += v
            ac_p += p
            lin.update(valor=v, pecas=p, valor_acum=ac_v, pecas_acum=ac_p)
        if b is not None and dia_ant is not None:
            r = b.get(dia_ant)
            v, p = (float(r.valor), float(r.pecas)) if r else (0.0, 0.0)
            an_v += v
            an_p += p
            lin.update(valor_ant=v, pecas_ant=p, valor_acum_ant=an_v, pecas_acum_ant=an_p)
        linhas.append(lin)
    df = pd.DataFrame(linhas)
    for col in ["valor", "pecas", "valor_acum", "pecas_acum",
                "valor_ant", "pecas_ant", "valor_acum_ant", "pecas_acum_ant"]:
        if col not in df:
            df[col] = float("nan")

    def var(x, y):
        return (x / y - 1).where((y != 0) & x.notna() & y.notna())

    df["var_valor"] = var(df["valor"], df["valor_ant"])
    df["var_pecas"] = var(df["pecas"], df["pecas_ant"])
    df["var_valor_acum"] = var(df["valor_acum"], df["valor_acum_ant"])
    df["var_pecas_acum"] = var(df["pecas_acum"], df["pecas_acum_ant"])
    return df


# ---------- Excel ----------
FONTE = "Arial"
COR = "4A2C5E"
F_TITULO = Font(name=FONTE, size=14, bold=True, color=COR)
F_SUB = Font(name=FONTE, size=9, italic=True, color="666666")
F_CAB = Font(name=FONTE, size=10, bold=True, color="FFFFFF")
F_TXT = Font(name=FONTE, size=10)
F_NEG = Font(name=FONTE, size=10, bold=True)
F_DESTAQUE = Font(name=FONTE, size=10, bold=True, color=COR)
FILL_CAB = PatternFill("solid", fgColor=COR)
FILL_GRUPO = PatternFill("solid", fgColor="6B4A80")
FILL_REF = PatternFill("solid", fgColor="EDE7F1")
FILL_FUTURO = PatternFill("solid", fgColor="F5F5F5")
LINHA = Side(style="thin", color="BBBBBB")
SEP = Border(left=Side(style="thin", color=COR))
FMT_RS = 'R$ #,##0.00;-R$ #,##0.00;"-"'
FMT_QTD = '#,##0;-#,##0;"-"'
FMT_PCT = '+0.0%;-0.0%;0.0%'
FMT_DATA = "dd/mm/yyyy"
VERDE, VERMELHO = "1E7B34", "B3261E"

# (cabeçalho, coluna do DataFrame, formato, largura)
BLOCOS = [
    ("{atual}", [("Data", "data", FMT_DATA, 11), ("Dia", "dia_sem", None, 5),
                 ("Valor do dia", "valor", FMT_RS, 14), ("Peças do dia", "pecas", FMT_QTD, 8),
                 ("Valor acumulado", "valor_acum", FMT_RS, 15), ("Peças acumuladas", "pecas_acum", FMT_QTD, 11)]),
    ("{anterior}", [("Data", "data_ant", FMT_DATA, 11), ("Dia", "dia_sem_ant", None, 5),
                    ("Valor do dia", "valor_ant", FMT_RS, 14), ("Peças do dia", "pecas_ant", FMT_QTD, 8),
                    ("Valor acumulado", "valor_acum_ant", FMT_RS, 15),
                    ("Peças acumuladas", "pecas_acum_ant", FMT_QTD, 11)]),
    ("Variação {atual} x {anterior}", [("Valor do dia", "var_valor", FMT_PCT, 9), ("Peças do dia", "var_pecas", FMT_PCT, 9),
                     ("Valor acumulado", "var_valor_acum", FMT_PCT, 11),
                     ("Peças acumuladas", "var_pecas_acum", FMT_PCT, 11)]),
]


def _cel(ws, r, c, v, fmt=None, font=F_TXT, fill=None, align=None, border=None):
    cel = ws.cell(r, c, None if (v is None or (isinstance(v, float) and pd.isna(v))) else v)
    cel.font = font
    if fmt:
        cel.number_format = fmt
    if fill:
        cel.fill = fill
    if align:
        cel.alignment = align
    if border:
        cel.border = border
    return cel


def gravar_excel(abas, caminho: Path, ano, mes, data_ref, hora_ref, parcial):
    """Um Excel com uma aba (uma página A4 paisagem) por item de abas.

    abas: lista de dicts com nome (da aba), df (de montar_tabela), escopo ("Rede inteira", "Loja 2 - Bangu"),
    fonte_ant (texto da fonte do ano anterior) e, opcionalmente, loja (nome que vai no título).
    """
    wb = Workbook()
    wb.remove(wb.active)
    for aba in abas:
        ws = wb.create_sheet(aba["nome"][:31])
        _desenhar_aba(ws, aba["df"], ano, mes, data_ref, hora_ref, aba["fonte_ant"], parcial, aba["escopo"],
                      aba.get("loja"))
    wb.save(caminho)


def _desenhar_aba(ws, df, ano, mes, data_ref, hora_ref, fonte_ant, parcial, escopo, loja=None):
    rot_atual = f"{MESES[mes - 1].capitalize()} {ano}"
    rot_ant = f"{MESES[mes - 1].capitalize()} {ano - 1}"
    ws.sheet_view.showGridLines = False

    ws["A1"] = (f"{loja}: v" if loja else "V") + f"endas dia a dia: {rot_atual} x {rot_ant}"
    ws["A1"].font = F_TITULO
    ws["A2"] = (f"{escopo}, venda líquida (vendas − devoluções − trocas). Dados até {data_ref:%d/%m/%Y}"
                + (f", última venda às {hora_ref}" if hora_ref else "")
                + f". Gerado em {dt.datetime.now():%d/%m/%Y %H:%M}.")
    ws["A2"].font = F_SUB
    ws["A3"] = f"Fonte {ano}: Microvix. Fonte {ano - 1}: {fonte_ant}."
    ws["A3"].font = F_SUB

    # resumo: acumulado até data_ref nos dois anos
    ref = df[df["data"] == data_ref].iloc[0]
    tem_ant = ref[["valor_acum_ant"]].notna().all()
    r = 5
    _cel(ws, r, 1, f"Acumulado de 1 a {data_ref.day}", font=F_DESTAQUE)
    cab = ["", rot_atual, rot_ant, "Variação"]
    for i, t in enumerate(cab):
        _cel(ws, r + 1, i * 2 if i else 1, t, font=F_CAB, fill=FILL_CAB,
             align=Alignment(horizontal="center"))
    for i in range(1, 4):
        ws.merge_cells(start_row=r + 1, start_column=i * 2, end_row=r + 1, end_column=i * 2 + 1)
    for j, (rot, col, fmt) in enumerate([("Valor", "valor_acum", FMT_RS), ("Peças", "pecas_acum", FMT_QTD)]):
        lin = r + 2 + j
        _cel(ws, lin, 1, rot, font=F_NEG)
        _cel(ws, lin, 2, ref[col], fmt, font=F_NEG)
        _cel(ws, lin, 4, ref[col + "_ant"] if tem_ant else None, fmt, font=F_NEG)
        v = ref["var_" + col]
        c = _cel(ws, lin, 6, v, FMT_PCT, font=F_NEG)
        if pd.notna(v):
            c.font = Font(name=FONTE, size=10, bold=True, color=VERDE if v >= 0 else VERMELHO)
        for cc in (2, 4, 6):
            ws.merge_cells(start_row=lin, start_column=cc, end_row=lin, end_column=cc + 1)
    if tem_ant:
        tot_ant = df["valor_acum_ant"].dropna().iloc[-1]
        pec_ant = df["pecas_acum_ant"].dropna().iloc[-1]
        _cel(ws, r + 4, 1, f"{rot_ant} fechou com {_rs(tot_ant)} e {f'{pec_ant:,.0f}'.replace(',', '.')} peças.",
             font=F_SUB)

    # tabela diária
    r0 = r + 6
    c = 1
    for titulo, cols in BLOCOS:
        t = titulo.format(atual=rot_atual, anterior=rot_ant)
        _cel(ws, r0, c, t, font=F_CAB, fill=FILL_GRUPO, align=Alignment(horizontal="center"))
        ws.merge_cells(start_row=r0, start_column=c, end_row=r0, end_column=c + len(cols) - 1)
        for k, (cabecalho, _, _, larg) in enumerate(cols):
            _cel(ws, r0 + 1, c + k, cabecalho, font=F_CAB, fill=FILL_CAB,
                 align=Alignment(horizontal="center", vertical="center", wrap_text=True),
                 border=SEP if k == 0 and c > 1 else None)
            ws.column_dimensions[get_column_letter(c + k)].width = larg
        c += len(cols)
    ws.row_dimensions[r0 + 1].height = 28

    for i, lin in enumerate(df.itertuples(index=False)):
        rr = r0 + 2 + i
        e_ref = lin.data == data_ref
        futuro = lin.data > data_ref
        c = 1
        for _, cols in BLOCOS:
            for k, (_, col, fmt, _) in enumerate(cols):
                v = getattr(lin, col)
                fonte = F_NEG if e_ref else F_TXT
                if col.startswith("var_") and v is not None and pd.notna(v):
                    fonte = Font(name=FONTE, size=10, bold=e_ref, color=VERDE if v >= 0 else VERMELHO)
                _cel(ws, rr, c + k, v, fmt, font=fonte,
                     fill=FILL_REF if e_ref else (FILL_FUTURO if futuro else None),
                     align=Alignment(horizontal="center") if col.startswith("dia_sem") else None,
                     border=Border(left=SEP.left, bottom=LINHA) if k == 0 and c > 1 else Border(bottom=LINHA))
            c += len(cols)

    fim = r0 + 2 + len(df)
    notas = [
        "Comparação pela data do calendário (1º com 1º). O dia da semana de cada ano aparece ao lado.",
        "Linha destacada = último dia com dados. Dias seguintes em cinza: ainda não aconteceram.",
        "Dia sem venda (loja fechada) conta como zero e o acumulado se mantém.",
        "Variação = atual ÷ ano anterior − 1; fica vazia quando o ano anterior é zero ou não tem dado.",
    ]
    if parcial:
        notas.insert(1, f"{data_ref:%d/%m} está parcial (dados até {hora_ref}); a variação do dia e do "
                        "acumulado compara com o dia inteiro do ano anterior.")
    if not tem_ant:
        notas.insert(0, f"SEM DADOS DE {rot_ant.upper()}: confira a extração de vendas do Alterdata em "
                        "data/raw/import/extracao_vendas.xlsx"
                        + (" e o cadastro de filiais em data/raw/import/extracao_filial.xlsx" if loja else "")
                        + " e rode de novo.")
    elif loja and df["valor_acum_ant"].dropna().iloc[-1] == 0 and df["pecas_acum_ant"].dropna().iloc[-1] == 0:
        notas.insert(0, f"Sem vendas desta loja em {rot_ant}: a variação fica vazia.")
    for j, n in enumerate(notas):
        _cel(ws, fim + 1 + j, 1, n, font=F_SUB)

    ws.freeze_panes = ws.cell(r0 + 2, 3)
    ws.print_title_rows = f"{r0}:{r0 + 1}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1      # uma página só (A4 paisagem)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.3


def _rs(v):
    return ("R$ " + f"{v:,.2f}").replace(",", "X").replace(".", ",").replace("X", ".")


def gerar_pdf(xlsx: Path) -> Path:
    """Converte o Excel em PDF com o LibreOffice, ao lado do Excel (mesmas funções do pdf_relatorios.py)."""
    from pdf_relatorios import converter_pdf, localizar_soffice, publicar
    destino = xlsx.with_suffix(".pdf")
    with tempfile.TemporaryDirectory() as tmp:
        pdf_tmp = converter_pdf(localizar_soffice(), xlsx, Path(tmp))
        publicar(pdf_tmp, destino)
    return destino


# ---------- main ----------
def ano_anterior_lojas_alterdata(itens, ini_ant, fim_ant, arq_filiais: Path, cnpjs: set[str], fonte_ant: str):
    """Ano anterior por loja a partir do Alterdata: (DataFrame data/cnpj/pecas/valor ou None, texto da fonte)."""
    if not arq_filiais.is_file():
        print(f"AVISO: cadastro de filiais não encontrado ({relativo(arq_filiais)}): "
              "as lojas saem sem o ano anterior")
        return None, f"sem dados: cadastro de filiais do Alterdata não encontrado ({arq_filiais.name})"
    try:
        de_para = ler_filiais(arq_filiais)
    except ValueError as e:
        print(f"AVISO: {e}: as lojas saem sem o ano anterior")
        return None, f"sem dados: cadastro de filiais do Alterdata ilegível ({arq_filiais.name})"
    por_filial, _, _ = vendas_alterdata(itens, ini_ant, fim_ant, por_filial=True)   # avisos já impressos
    df, avisos = lojas_alterdata(por_filial, de_para, cnpjs)
    for a in avisos:
        print(f"AVISO: {a}")
    return df, fonte_ant[:-1] + f", loja pelo CNPJ da filial em {arq_filiais.name})"


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--mes", help="mês a comparar, AAAA-MM (padrão: mês da última venda)")
    ap.add_argument("--legado", default=str(ALTERDATA),
                    help="extração de vendas do Alterdata (padrão: data/raw/import/extracao_vendas.xlsx)")
    ap.add_argument("--filiais", default=str(FILIAIS),
                    help="cadastro de filiais do Alterdata, de-para filial -> loja pelo CNPJ "
                         "(padrão: data/raw/import/extracao_filial.xlsx)")
    ap.add_argument("--ate", help="último dia a considerar, AAAA-MM-DD (padrão: ontem)")
    ap.add_argument("--sem-pdf", action="store_true", help="grava só o Excel")
    ap.add_argument("--saida", default=str(SAIDA), help="pasta de saída")
    args = ap.parse_args()

    con = duckdb.connect()
    con.sql(f"create view fato_vendas as select * from read_parquet('{(CUR / 'fato_vendas').as_posix()}.parquet')")
    min_data, max_data = con.execute("select min(data), max(data) from fato_vendas").fetchone()

    hoje = dt.date.today()
    corte = dt.date.fromisoformat(args.ate) if args.ate else hoje - dt.timedelta(days=1)
    ultimo_dado = min(max_data, corte)
    if max_data < corte:
        print(f"AVISO: a fato_vendas vai só até {max_data:%d/%m/%Y} (corte pedido: {corte:%d/%m/%Y}). "
              "Confira se a extração do Microvix rodou.")
    if args.mes:
        ano, mes = map(int, args.mes.split("-"))
    else:
        ano, mes = ultimo_dado.year, ultimo_dado.month
    ini = dt.date(ano, mes, 1)
    fim = dt.date(ano, mes, calendar.monthrange(ano, mes)[1])
    data_ref = min(ultimo_dado, fim)
    if data_ref < ini:
        raise SystemExit(f"Sem vendas em {mes:02d}/{ano} até {ultimo_dado:%d/%m/%Y} na fato_vendas.")
    hora_ref = con.execute("select max(hora) from fato_vendas where data = ?", [data_ref]).fetchone()[0]
    parcial = data_ref >= hoje

    atual = vendas_microvix(con, ini, data_ref)
    atual_lojas = vendas_microvix(con, ini, data_ref, por_loja=True)
    lojas = con.execute(f"""
        select codigo_loja, nome_loja, cnpj from read_parquet('{(CUR / 'dim_loja').as_posix()}.parquet')
        order by codigo_loja
    """).fetchall()
    cnpjs = {c for _, _, c in lojas}

    # ano anterior: Microvix se cobre o mês inteiro; senão, arquivo legado
    ini_ant = dt.date(ano - 1, mes, 1)
    fim_ant = dt.date(ano - 1, mes, calendar.monthrange(ano - 1, mes)[1])
    anterior, fonte_ant, motivo_sem_ant = None, "sem dados", None
    anterior_lojas, fonte_ant_lojas = None, None
    if min_data <= ini_ant:
        anterior, fonte_ant = vendas_microvix(con, ini_ant, fim_ant), "Microvix"
        anterior_lojas = vendas_microvix(con, ini_ant, fim_ant, por_loja=True)
    else:
        arq = Path(args.legado)
        if not arq.is_file():
            motivo_sem_ant = f"extração do Alterdata não encontrada ({relativo(arq)})"
        else:
            try:
                itens = ler_alterdata(arq, CUR / f"alterdata_{arq.stem}.parquet")
            except ValueError as e:
                itens = None
                print(f"AVISO: {e}")
            if itens is not None:
                dia, avisos, descarte = vendas_alterdata(itens, ini_ant, fim_ant)
                for a in avisos:
                    print(f"AVISO: {a}")
                if dia.empty:
                    motivo_sem_ant = f"{arq.name} não tem vendas entre {ini_ant:%d/%m/%Y} e {fim_ant:%d/%m/%Y}"
                else:
                    anterior = dia
                    fora = [f"sem {nome} ({_rs(v)})" for nome, (_, v) in descarte["filiais"].items()]
                    n_ac, v_ac = descarte["acertos"]
                    if n_ac:
                        fora.append(f"sem {n_ac} lançamento(s) de acerto ({_rs(v_ac)})")
                    fonte_ant = f"Alterdata ({arq.name}" + (", " + ", ".join(fora) if fora else "") + ")"
                    anterior_lojas, fonte_ant_lojas = ano_anterior_lojas_alterdata(
                        itens, ini_ant, fim_ant, Path(args.filiais), cnpjs, fonte_ant)

    # venda do Microvix de cnpj que não é loja do dim_loja: só na rede
    for nome, df_l in ((ano, atual_lojas), (ano - 1, anterior_lojas)):
        if df_l is not None:
            sem = df_l[~df_l["cnpj"].isin(cnpjs)]
            for c, g in sem.groupby("cnpj"):
                print(f"AVISO: cnpj {c} sem loja no dim_loja ({_rs(g['valor'].sum())} em {nome}): conta só na rede")

    df = montar_tabela(atual, anterior, ano, mes, data_ref)
    abas_lojas = []
    for codigo, nome, cnpj in lojas:
        a = atual_lojas[atual_lojas["cnpj"] == cnpj]
        b = anterior_lojas[anterior_lojas["cnpj"] == cnpj] if anterior_lojas is not None else None
        abas_lojas.append({
            "nome": nome, "loja": nome, "df": montar_tabela(a, b, ano, mes, data_ref),
            "escopo": f"Loja {codigo} - {nome}" + (" (inclui o e-commerce)" if codigo == 1 else ""),
            "fonte_ant": fonte_ant_lojas or fonte_ant,
        })

    pasta = Path(args.saida)
    pasta.mkdir(parents=True, exist_ok=True)
    sufixo = f"{ano}-{mes:02d}_{data_ref:%Y-%m-%d}.xlsx"
    caminho = pasta / f"comparativo_diario_{sufixo}"
    caminho_lojas = pasta / f"comparativo_diario_lojas_{sufixo}"
    gravar_excel([{"nome": "Comparativo diário", "df": df, "escopo": "Rede inteira", "fonte_ant": fonte_ant}],
                 caminho, ano, mes, data_ref, hora_ref, parcial)
    gravar_excel(abas_lojas, caminho_lojas, ano, mes, data_ref, hora_ref, parcial)
    erros_pdf = {}
    if not args.sem_pdf:
        for c in (caminho, caminho_lojas):
            try:
                gerar_pdf(c)
            except Exception as e:  # sem LibreOffice, PDF aberto num leitor etc.: o Excel já está gravado
                erros_pdf[c] = str(e)

    ref = df[df["data"] == data_ref].iloc[0]
    print(f"{MESES[mes - 1]} {ano}, de 1 a {data_ref.day}: {_rs(ref.valor_acum)} e {ref.pecas_acum:.0f} peças")
    if anterior is not None:
        print(f"{MESES[mes - 1]} {ano - 1}, mesmo período: {_rs(ref.valor_acum_ant)} e "
              f"{ref.pecas_acum_ant:.0f} peças ({fonte_ant})")
    else:
        motivo = motivo_sem_ant or "a extração do Alterdata não pôde ser lida"
        print(f"AVISO: ano anterior em branco: sem vendas de {MESES[mes - 1]} {ano - 1} no Microvix (começa em "
              f"{min_data:%d/%m/%Y}) e {motivo}.")
    for aba in abas_lojas:
        r = aba["df"][aba["df"]["data"] == data_ref].iloc[0]
        var = f" ({r.var_valor_acum:+.1%} no valor)" if pd.notna(r.var_valor_acum) else ""
        print(f"  {aba['nome']}: {_rs(r.valor_acum)} e {r.pecas_acum:.0f} peças{var}")
    for c in (caminho, caminho_lojas):
        rel = Path(relativo(c))
        print(f"Gravado: {rel}")
        if not args.sem_pdf and c not in erros_pdf:
            print(f"Gravado: {rel.with_suffix('.pdf')}")
    for c, erro in erros_pdf.items():
        print(f"ALERTA: PDF de {c.name} não gerado ({erro})")
    return 3 if erros_pdf else 0


if __name__ == "__main__":
    sys.exit(main())
