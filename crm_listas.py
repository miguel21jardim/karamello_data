"""CRM, etapa 5: listas da semana das vendedoras, com o link do WhatsApp e a mensagem pronta. Lógica em crm/listas.py.

Lê:
    data/gold/crm/clientes_segmentos.parquet       segmentos e carteiras (python crm_clientes.py antes)
    data/curated/fato_vendas, dim_produto, dim_loja, dim_vendedor, fato_entradas, fato_estoque
    data/gold/crm/listas/historico.parquet         quem já foi chamada (regra dos 14 dias e medição)
Grava, em data/gold/crm/listas/AAAA-MM-DD/ (a segunda-feira da semana):
    <loja> - <vendedora>.pdf                       lista de cada vendedora, por dia, com o link do WhatsApp
    loja_<loja>.xlsx                               lista da loja para a gerente (inclui o grupo de controle)
    lista_semana.parquet                           todas as linhas da semana
e acrescenta a semana em data/gold/crm/listas/historico.parquet (rodar de novo a mesma semana substitui).

A lista só traz nome, celular e o histórico de compra: nada de CPF.

Uso:
    python crm_listas.py                         # semana que começa hoje (segunda) ou na próxima segunda
    python crm_listas.py --semana 2026-12-21
    python crm_listas.py --sem-pdf               # só Excel e parquet (sem LibreOffice)
    python crm_listas.py --simular               # gera os arquivos sem gravar no histórico
"""
import argparse
import datetime as dt
import re
import sys
import tempfile
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from caminhos import CURATED, relativo
from crm import config, listas
from crm.clientes import sem_acento
from log_etapa import aviso

ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
ap.add_argument("--semana", help="segunda-feira da semana (AAAA-MM-DD); padrão: hoje, se segunda, ou a próxima")
ap.add_argument("--sem-pdf", action="store_true", help="não gera os PDFs")
ap.add_argument("--simular", action="store_true", help="não grava no histórico")
args = ap.parse_args()
P = config.carregar()

hoje = dt.date.today()
inicio = pd.Timestamp(args.semana) if args.semana else pd.Timestamp(hoje + dt.timedelta(days=(7 - hoje.weekday()) % 7))
if inicio.weekday() != 0:
    sys.exit(f"ERRO: --semana precisa ser uma segunda-feira ({inicio:%d/%m/%Y} é {listas.DIAS[inicio.weekday()]})")
fim = inicio + pd.Timedelta(days=P.listas_dias_semana - 1)

# ---------- leitura ----------
arq_seg = P.saida / "clientes_segmentos.parquet"
if not arq_seg.exists():
    sys.exit(f"ERRO: {relativo(arq_seg)} não existe. Rode: python crm_clientes.py")
seg = pd.read_parquet(arq_seg)
if "tipo_carteira" not in seg:
    sys.exit("ERRO: clientes_segmentos sem carteira. Rode o crm_clientes.py atualizado (etapa 4).")
idade = (pd.Timestamp(hoje) - pd.Timestamp(dt.datetime.fromtimestamp(arq_seg.stat().st_mtime).date())).days
if idade > 7:
    aviso(f"clientes_segmentos tem {idade} dias: rode o crm_clientes.py antes, para a lista sair atualizada")


def ler(nome, colunas=None):
    arq = CURATED / f"{nome}.parquet"
    if arq.exists():
        return pd.read_parquet(arq)
    aviso(f"{relativo(arq)} não encontrado")
    return pd.DataFrame(columns=colunas or [])


fv = ler("fato_vendas")
produtos, lojas = ler("dim_produto"), ler("dim_loja")
vendedoras = ler("dim_vendedor", ["cod_vendedor", "nome_vendedor"])
entradas = ler("fato_entradas", ["cnpj", "cod_produto", "data", "origem"])
estoque = ler("fato_estoque", ["cnpj", "cod_produto", "estoque"])
PASTA = P.saida / "listas"
ARQ_HIST = PASTA / "historico.parquet"
historico = pd.read_parquet(ARQ_HIST) if ARQ_HIST.exists() else pd.DataFrame(
    columns=["semana", "data_contato", "cod_cliente", "responsavel", "loja", "motivo", "grupo"])
historico = historico[pd.to_datetime(historico["semana"]) != inicio]      # rodar de novo substitui a semana

# ---------- lista ----------
lst = listas.montar(seg, fv, produtos, lojas, entradas, estoque, historico, vendedoras, inicio, P)
if lst.empty:
    aviso("nenhuma cliente para chamar nesta semana")
    sys.exit(0)

SAIDA = PASTA / f"{inicio:%Y-%m-%d}"
SAIDA.mkdir(parents=True, exist_ok=True)
fmt_data = lambda d: pd.Timestamp(d).strftime("%d/%m/%Y") if pd.notna(d) else ""  # noqa: E731


def celular_fmt(c):
    c = str(c or "")
    return f"({c[:2]}) {c[2:7]}-{c[7:]}" if len(c) == 11 else c


def ultima_txt(r):
    partes = [fmt_data(r["ultima_compra"])]
    if r.get("ultima_peca"):
        partes.append(f"{r['ultima_peca']} ({r['ultimo_tamanho']})")
    return " · ".join(p for p in partes if p)


lst["Cliente"] = lst["nome"].map(lambda n: str(n or "").title())
lst["Celular"] = lst["celular"].map(celular_fmt)
lst["Última compra"] = [ultima_txt(r) for _, r in lst.iterrows()]
lst["Prefere"] = [" · ".join(x for x in [str(t or ""), str(c or "")] if x)
                  for t, c in zip(lst["tamanhos_preferidos"].fillna(""), lst["categorias_preferidas"].fillna(""))]
lst["grupo"] = lst["controle"].map({True: "controle", False: "lista"})

# ---------- histórico ----------
novo = pd.DataFrame({"semana": inicio, "data_contato": lst["data_contato"], "cod_cliente": lst["cod_cliente"],
                     "responsavel": lst["responsavel"], "loja": lst["loja_carteira"], "motivo": lst["motivo"],
                     "segmento": lst["segmento"].astype(str), "grupo": lst["grupo"]})
cols_parquet = ["cod_cliente", "Cliente", "celular", "segmento", "loja_carteira", "responsavel", "dia_semana",
                "data_contato", "motivo", "motivo_texto", "peca_sugerida", "Última compra", "Prefere", "mensagem",
                "link", "grupo"]
out = lst[cols_parquet].copy()
out["segmento"] = out["segmento"].astype(str)
out.to_parquet(SAIDA / "lista_semana.parquet", index=False)
if not args.simular:
    PASTA.mkdir(parents=True, exist_ok=True)
    h = pd.concat([historico, novo], ignore_index=True) if len(historico) else novo
    tmp = ARQ_HIST.with_suffix(".tmp")
    h.to_parquet(tmp, index=False)
    tmp.replace(ARQ_HIST)

# ---------- Excel e PDF ----------
ROXO = "4A2C5E"
F_TIT, F_SUB = Font(name="Arial", size=13, bold=True, color=ROXO), Font(name="Arial", size=9, italic=True)
F_CAB, F_TXT = Font(name="Arial", size=9, bold=True, color="FFFFFF"), Font(name="Arial", size=9)
F_DIA, F_LINK = Font(name="Arial", size=10, bold=True, color=ROXO), Font(name="Arial", size=9, color="0563C1",
                                                                        underline="single")
FILL_CAB, FILL_DIA = PatternFill("solid", fgColor=ROXO), PatternFill("solid", fgColor="EDE7F1")
BORDA = Border(*(Side(style="thin", color="BFBFBF"),) * 4)
COLS_PDF = [("Cliente", 26), ("Celular", 16), ("Segmento", 10), ("Motivo", 22), ("Última compra", 36),
            ("Prefere", 22), ("Peça sugerida", 26), ("WhatsApp", 15)]


def slug(t):
    return re.sub(r"[^A-Za-z0-9]+", "_", sem_acento(t).title()).strip("_")


def planilha_impressao(df: pd.DataFrame, titulo: str, sub: str) -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "Lista"
    ws["A1"], ws["A1"].font = titulo, F_TIT
    ws["A2"], ws["A2"].font = sub, F_SUB
    for j, (nome, larg) in enumerate(COLS_PDF, start=1):
        c = ws.cell(row=3, column=j, value=nome)
        c.font, c.fill, c.border = F_CAB, FILL_CAB, BORDA
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(j)].width = larg
    lin = 4
    for (_, dia_txt, data), g in df.groupby(["dia", "dia_semana", "data_contato"], sort=True):
        ws.merge_cells(start_row=lin, start_column=1, end_row=lin, end_column=len(COLS_PDF))
        c = ws.cell(row=lin, column=1, value=f"{dia_txt}, {data:%d/%m} · {len(g)} contato(s)")
        c.font, c.fill = F_DIA, FILL_DIA
        lin += 1
        for _, r in g.iterrows():
            valores = [r["Cliente"], r["Celular"], str(r["segmento"]), r["motivo_texto"], r["Última compra"],
                       r["Prefere"], r["peca_sugerida"], "Abrir conversa"]
            for j, v in enumerate(valores, start=1):
                c = ws.cell(row=lin, column=j, value=v)
                c.font, c.border = F_TXT, BORDA
                c.alignment = Alignment(vertical="top", wrap_text=True)
            link = ws.cell(row=lin, column=len(COLS_PDF))
            link.hyperlink, link.font = r["link"], F_LINK
            lin += 1
    ws.print_title_rows = "3:3"
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.oddFooter.center.text = "Página &P de &N"
    return wb


resumo_pdf, falhas = [], []
soffice = None
if not args.sem_pdf:
    try:
        import pdf_relatorios as pr
        soffice = pr.localizar_soffice()
    except Exception as e:  # noqa: BLE001
        aviso(f"PDFs não gerados: {e}")

periodo = f"{inicio:%d/%m} a {fim:%d/%m/%Y}"
for (loja, resp), g in lst[~lst["controle"]].groupby(["loja_carteira", "responsavel"]):
    nome_arq = f"{slug(loja)}_{slug(resp)}"
    resumo_pdf.append((loja, resp, len(g)))
    if soffice is None:
        continue
    wb = planilha_impressao(g, f"Karamello · Clientes da semana · {resp}",
                            f"{loja} · {periodo} · {len(g)} contatos. Toque em \"Abrir conversa\": a mensagem já vem "
                            "escrita; revise, anexe a foto e envie. Cliente que pedir para não receber: avise a gerente.")
    with tempfile.TemporaryDirectory() as tmp:
        xlsx = Path(tmp) / f"{nome_arq}.xlsx"
        wb.save(xlsx)
        try:
            pdf = pr.converter_pdf(soffice, xlsx, Path(tmp))
            pr.publicar(pdf, SAIDA / f"{nome_arq}.pdf")
        except pr.ErroPDF as e:
            falhas.append(f"{nome_arq}: {e}")

# Excel por loja (gerente): todas as linhas, inclusive o controle, com a mensagem
cols_xlsx = [("dia_semana", "Dia"), ("data_contato", "Data"), ("responsavel", "Responsável"), ("Cliente", "Cliente"),
             ("Celular", "Celular"), ("segmento", "Segmento"), ("motivo_texto", "Motivo"),
             ("Última compra", "Última compra"), ("Prefere", "Prefere"), ("peca_sugerida", "Peça sugerida"),
             ("grupo", "Grupo"), ("mensagem", "Mensagem"), ("link", "Link")]
for loja, g in lst.groupby("loja_carteira"):
    df = g[[c for c, _ in cols_xlsx]].rename(columns=dict(cols_xlsx)).copy()
    df["Data"] = pd.to_datetime(df["Data"]).dt.date
    df["Segmento"] = df["Segmento"].astype(str)
    res = (g.assign(grupo=g["grupo"]).pivot_table(index="responsavel", columns="motivo_texto", values="cod_cliente",
                                                   aggfunc="count", fill_value=0))
    res["Total"] = res.sum(axis=1)
    res["Controle (não chamar)"] = g[g["controle"]].groupby("responsavel").size()
    res = res.fillna(0).astype(int).reset_index().rename(columns={"responsavel": "Responsável"})
    arq = SAIDA / f"loja_{slug(loja)}.xlsx"
    with pd.ExcelWriter(arq, engine="openpyxl") as xw:
        for nome, d in [("Resumo", res), ("Lista", df)]:
            d.to_excel(xw, index=False, sheet_name=nome)
            ws = xw.sheets[nome]
            for j, col in enumerate(d.columns, start=1):
                c = ws.cell(row=1, column=j)
                c.font, c.fill = F_CAB, FILL_CAB
                larg = max([len(str(col))] + [len(str(v)) for v in d[col].head(200)])
                ws.column_dimensions[get_column_letter(j)].width = min(larg + 2, 45)
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
        ws = xw.sheets["Lista"]
        jl = len(cols_xlsx)
        for i in range(2, len(df) + 2):
            c = ws.cell(row=i, column=jl)
            c.hyperlink, c.value, c.font = c.value, "Abrir conversa", F_LINK
        notas = pd.DataFrame({"Nota": [
            f"Semana de {periodo}. Gerado em {dt.datetime.now():%d/%m/%Y %H:%M}.",
            "Grupo 'controle': sorteadas para NÃO serem chamadas nesta semana. Servem para medir se a lista traz "
            "compra a mais (etapa 6). Não estão no PDF das vendedoras.",
            *[f"{k}: {v}" for k, v in P.tabela() if k.startswith("Listas")],
            "Prioridade: aniversário > agradecer 1ª compra > convite 2ª compra > VIP com novidade no tamanho > "
            "chegou no tamanho > marco de dias sem compra > reativação de inativas (só se sobrar espaço).",
            "Clientes da carteira da loja vão para a vendedora da loja com mais espaço na semana.",
            "Cliente que pedir para não receber: anotar em ref/crm_optout.csv (sai na semana seguinte).",
        ]})
        notas.to_excel(xw, index=False, sheet_name="Notas")
        xw.sheets["Notas"].column_dimensions["A"].width = 120

# ---------- resumo ----------
n_ctrl = int(lst["controle"].sum())
print(f"semana {periodo}: {len(lst) - n_ctrl:,} contatos em {len(resumo_pdf)} listas + {n_ctrl:,} no controle")
print("motivos: " + " · ".join(f"{k} {v:,}" for k, v in lst["motivo_texto"].value_counts().items()))
for f in falhas:
    aviso(f"PDF não gerado: {f}")
print(f"gravado: {relativo(SAIDA)}" + ("" if args.simular else f" e {relativo(ARQ_HIST)}"))
sys.exit(1 if falhas else 0)
