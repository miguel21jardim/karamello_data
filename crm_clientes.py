"""CRM, etapas 2 a 4: tabela de clientes (dim_cliente), segmentos e carteiras. Lógica em crm/, parâmetros em crm.yaml.

Lê:
    data/raw/LinxClientesFornec/clientes.parquet   cadastro do Microvix (extract.py clientes)
    data/curated/fato_vendas.parquet               precisa da coluna cod_cliente (transform.py de 18/12/2026)
    data/curated/dim_produto, dim_loja, dim_vendedor
    data/raw/import/extracao_clientes.xlsx         Alterdata: última compra, atacado (opcional)
    data/raw/import/extracao_vendedores.xlsx       Alterdata: CPF das vendedoras/funcionárias (opcional)
    ref/crm_ajustes.csv, ref/crm_optout.csv        ajustes manuais e pedidos para não receber
    ref/crm_carteira.csv                           cliente passada à mão para outra vendedora
Grava:
    data/curated/dim_cliente.parquet               todos os cadastros, com contato normalizado e flags
    data/gold/crm/clientes_segmentos.parquet       dim_cliente + métricas de compra + segmento + carteira
    data/gold/crm/crm_clientes.xlsx                Resumo (segmento x loja), Carteiras (vendedora x segmento),
                                                   Clientes (sem CPF), Notas

Uso:
    python crm_clientes.py
    python crm_clientes.py --sem-alterdata      # pula a leitura do Alterdata (mais rápido; Nova/Inativa ficam
                                                # só com o histórico do Microvix)
    python -m unittest tests.test_crm -v
"""
import argparse
import datetime as dt
import sys

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from caminhos import CURATED, RAW, REF, relativo
from crm import carteira, config, segmentos
from crm.clientes import montar_dim_cliente, so_digitos
from log_etapa import aviso

ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
ap.add_argument("--sem-alterdata", action="store_true", help="não lê o cadastro do Alterdata")
args = ap.parse_args()
P = config.carregar()

# ---------- leitura ----------
fv = pd.read_parquet(CURATED / "fato_vendas.parquet")
if "cod_cliente" not in fv:
    sys.exit("ERRO: fato_vendas sem cod_cliente. Rode o transform.py atualizado (18/12/2026) antes.")
arq_cad = RAW / "LinxClientesFornec" / "clientes.parquet"
if not arq_cad.exists():
    sys.exit(f"ERRO: {relativo(arq_cad)} não existe. Rode: python extract.py clientes")
cad = pd.read_parquet(arq_cad)
produtos = pd.read_parquet(CURATED / "dim_produto.parquet")
lojas = pd.read_parquet(CURATED / "dim_loja.parquet")
arq_vend = CURATED / "dim_vendedor.parquet"
vendedoras = pd.read_parquet(arq_vend) if arq_vend.exists() else pd.DataFrame(columns=["cod_vendedor", "nome_vendedor"])


def ler_csv(nome, colunas):
    arq = REF / nome
    if not arq.exists():
        return pd.DataFrame(columns=colunas)
    df = pd.read_csv(arq, dtype=str, comment="#").fillna("")
    faltam = set(colunas) - set(df.columns)
    if faltam:
        sys.exit(f"ERRO: ref/{nome} sem a(s) coluna(s) {', '.join(sorted(faltam))}")
    return df


ajustes = ler_csv("crm_ajustes.csv", ["cod_cliente", "tipo"])
optout = ler_csv("crm_optout.csv", ["cod_cliente"])
ajustes_cart = ler_csv("crm_carteira.csv", ["cod_cliente", "cod_vendedor"])

alt_cli, cpfs_func = None, set()
arq_alt, arq_alt_v = P.caminho(P.alterdata_clientes), P.caminho(P.alterdata_vendedores)
if args.sem_alterdata:
    aviso("--sem-alterdata: sem última compra e sem atacado do Alterdata")
else:
    if arq_alt.exists():
        print("lendo o cadastro do Alterdata (leva alguns minutos)...")
        alt_cli = pd.read_excel(arq_alt, dtype=str,
                                usecols=["CLI_CGC", "CLI_ATACADO", "CLI_ULT_COMPRA", "CLI_VENDEDOR", "CLI_FILIAL"])
    else:
        aviso(f"{relativo(arq_alt)} não encontrado: sem última compra e sem atacado do Alterdata")
    if arq_alt_v.exists():
        cpfs_func = set(pd.read_excel(arq_alt_v, dtype=str)["VEN_CPF"].map(so_digitos)) - {""}
    else:
        aviso(f"{relativo(arq_alt_v)} não encontrado: funcionárias só pelo ref/crm_ajustes.csv")

# ---------- etapa 2: dim_cliente ----------
data_ref = pd.Timestamp(fv["data"].max())
dim = montar_dim_cliente(cad, alt_cli, cpfs_func, ajustes, optout, data_ref, P)
CURATED.mkdir(parents=True, exist_ok=True)
dim.to_parquet(CURATED / "dim_cliente.parquet", index=False)
print(f"dim_cliente: {len(dim):,} cadastros · {dim['tem_whatsapp'].mean():.0%} com celular válido · "
      f"fora do CRM: " + ", ".join(f"{k} {v:,}" for k, v in dim["motivo_fora"].value_counts().items()))

# ---------- etapa 3: segmentos ----------
met = segmentos.metricas(fv, produtos, lojas, data_ref, P.vip_janela_dias)
seg = segmentos.segmentar(dim, met, data_ref, P)
seg = seg.merge(vendedoras[["cod_vendedor", "nome_vendedor"]].rename(
    columns={"cod_vendedor": "cod_vendedor_principal", "nome_vendedor": "vendedora_principal"}),
    on="cod_vendedor_principal", how="left")

# ---------- etapa 4: carteiras ----------
for col in ["ativo", "data_saida"]:
    if col not in vendedoras:
        vendedoras[col] = True if col == "ativo" else pd.NaT
cart = carteira.atribuir(seg, fv, vendedoras, lojas, ajustes_cart, data_ref, P)
seg = seg.merge(cart, on="cod_cliente", how="left").merge(
    vendedoras[["cod_vendedor", "nome_vendedor"]].rename(
        columns={"cod_vendedor": "cod_vendedor_carteira", "nome_vendedor": "vendedora_carteira"}),
    on="cod_vendedor_carteira", how="left")
ign = set(pd.to_numeric(ajustes_cart["cod_cliente"], errors="coerce").dropna().astype(int)) - set(
    seg.loc[seg["motivo_carteira"].astype(str).str.startswith("Ajuste manual"), "cod_cliente"])
if ign:
    aviso(f"ref/crm_carteira.csv: {len(ign)} linha(s) ignorada(s) (cliente fora do CRM ou vendedora sem carteira)")
P.saida.mkdir(parents=True, exist_ok=True)
seg_out = seg.copy()
seg_out["segmento"] = seg_out["segmento"].astype(str)
seg_out.to_parquet(P.saida / "clientes_segmentos.parquet", index=False)

# clientes identificadas sem cadastro (venda com código que não está no LinxClientesFornec)
sem_cad = set(met["cod_cliente"]) - set(dim["cod_cliente"])
if sem_cad:
    aviso(f"{len(sem_cad)} cliente(s) com venda e sem cadastro no LinxClientesFornec (rode extract.py clientes)")

# ---------- Excel ----------
com_compra = seg[seg["segmento"] != "Sem compra"]
resumo = (com_compra.assign(loja=com_compra["loja_principal"].fillna("(só Alterdata)"))
          .pivot_table(index="segmento", columns="loja", values="cod_cliente", aggfunc="count", fill_value=0,
                       observed=False))
resumo["Total"] = resumo.sum(axis=1)
resumo = resumo.reset_index()
contato = (com_compra.groupby("segmento", observed=False)
           .agg(clientes=("cod_cliente", "size"), com_whatsapp=("tem_whatsapp", "sum"),
                com_email=("email_valido", "sum"), com_aniversario=("mes_aniversario", "count"),
                valor_janela_vip=("valor_janela_vip", "sum"))
           .reset_index())
contato["pct_whatsapp"] = contato["com_whatsapp"] / contato["clientes"]
na_cart = seg[seg["tipo_carteira"].notna()].copy()
na_cart["dono"] = na_cart["vendedora_carteira"].fillna("(" + na_cart["tipo_carteira"].str.lower() + ")")
na_cart["loja_carteira"] = na_cart["loja_carteira"].fillna("(sem loja)")
carteiras = (na_cart.pivot_table(index=["loja_carteira", "dono"], columns="segmento", values="cod_cliente",
                                 aggfunc="count", fill_value=0, observed=True))
carteiras["Total"] = carteiras.sum(axis=1)
carteiras["com_whatsapp"] = na_cart.groupby(["loja_carteira", "dono"])["tem_whatsapp"].sum()
carteiras = carteiras.reset_index().rename(columns={"loja_carteira": "loja", "dono": "carteira"})
motivos = (na_cart.groupby(["tipo_carteira", "motivo_carteira"]).size().rename("clientes").reset_index())
fora = seg["motivo_fora"].value_counts().rename_axis("motivo_fora").reset_index(name="cadastros")

cols = ["cod_cliente", "nome", "segmento", "tipo_carteira", "loja_carteira", "vendedora_carteira",
        "motivo_carteira", "loja_principal", "vendedora_principal", "canal", "compras",
        "recorrente", "primeira_compra", "ultima_compra", "dias_sem_compra", "valor_liquido", "valor_janela_vip",
        "ticket", "pct_desconto", "tamanhos_preferidos", "categorias_preferidas", "celular", "tem_whatsapp",
        "email_valido", "mes_aniversario", "dia_aniversario", "bairro", "cidade", "loja_cadastro",
        "ult_compra_alterdata", "revendedora", "motivo_fora"]
base = com_compra[cols].sort_values(["segmento", "valor_janela_vip"], ascending=[True, False])
for c in ["primeira_compra", "ultima_compra", "ult_compra_alterdata"]:
    base[c] = pd.to_datetime(base[c]).dt.date
base["segmento"] = base["segmento"].astype(str)

notas = pd.DataFrame({"Nota": [
    f"Data de referência: {data_ref:%d/%m/%Y} (último dia com venda). Gerado em {dt.datetime.now():%d/%m/%Y %H:%M}.",
    "Segmento, na ordem: Fora do CRM (consumidor final, funcionária, coringa, opt-out) > Revendedora > VIP > "
    "Nova > Ativa > Em risco > Inativa > Adormecida > Sem compra.",
    *[f"{k}: {v}" for k, v in P.tabela()],
    f"Corte VIP nesta rodada: R$ {seg.attrs.get('corte_vip') or 0:,.2f} na janela.",
    "Compra = cupom com ao menos uma venda. Valor = faturamento líquido (vendas − devoluções − trocas).",
    "Última compra = a mais recente entre o Microvix (desde jul/2026) e o cadastro do Alterdata (ligado pelo CPF).",
    "Funcionária: CPF igual ao de vendedora/funcionária do Alterdata ou ref/crm_ajustes.csv. Revendedora: "
    "ref/crm_ajustes.csv" + (" ou atacado no Alterdata." if P.revendedora_por_atacado_alterdata else
                             " (a marca de atacado do Alterdata está desligada no crm.yaml)."),
    "Carteira: a vendedora que mais vendeu para a cliente nos últimos 12 meses (empate: a da última compra). "
    "Vendedora desligada, sem venda recente ou usuário genérico: clientes redistribuídas para a colega da loja com "
    "a menor carteira. E-commerce, revendedoras e clientes só com histórico no Alterdata ficam na carteira da loja; "
    "cadastro com loja MATRIZ ou vazia e sem compra no Microvix fica 'Sem loja'. Ajuste à mão: ref/crm_carteira.csv.",
    "Celular válido = celular brasileiro com DDD e 9 dígitos (o 9 é incluído nos números antigos).",
    "A aba Clientes não tem CPF. A base completa está em clientes_segmentos.parquet.",
]})
F_CAB, F_TXT = Font(name="Arial", size=10, bold=True, color="FFFFFF"), Font(name="Arial", size=10)
FILL = PatternFill("solid", fgColor="4A2C5E")


def aba(xw, df, nome, startrow=0, pct=()):
    df.to_excel(xw, index=False, sheet_name=nome, startrow=startrow)
    ws = xw.sheets[nome]
    for j, col in enumerate(df.columns, start=1):
        c = ws.cell(row=startrow + 1, column=j)
        c.font, c.fill = F_CAB, FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for (cel,) in ws.iter_rows(min_row=startrow + 2, max_row=startrow + 1 + len(df), min_col=j, max_col=j):
            cel.font = F_TXT
            if col in pct:
                cel.number_format = "0.0%"
            elif pd.api.types.is_float_dtype(df[col]):
                cel.number_format = "#,##0.00"
        larg = max([len(str(col))] + [len(str(v)) for v in df[col].head(300)])
        ws.column_dimensions[get_column_letter(j)].width = max(ws.column_dimensions[get_column_letter(j)].width or 0,
                                                               min(larg + 2, 40))


XLSX = P.saida / "crm_clientes.xlsx"
with pd.ExcelWriter(XLSX, engine="openpyxl") as xw:
    aba(xw, resumo, "Resumo")
    aba(xw, contato, "Resumo", startrow=len(resumo) + 3, pct={"pct_whatsapp"})
    aba(xw, fora, "Resumo", startrow=len(resumo) + len(contato) + 6)
    aba(xw, carteiras, "Carteiras")
    aba(xw, motivos, "Carteiras", startrow=len(carteiras) + 3)
    xw.sheets["Carteiras"].freeze_panes = "C2"
    aba(xw, base, "Clientes", pct={"pct_desconto"})
    xw.sheets["Clientes"].freeze_panes = "C2"
    xw.sheets["Clientes"].auto_filter.ref = xw.sheets["Clientes"].dimensions
    aba(xw, notas, "Notas")

print("segmentos: " + " · ".join(f"{k} {v:,}" for k, v in seg["segmento"].value_counts(sort=False).items() if v))
print("carteiras: " + " · ".join(f"{k} {v:,}" for k, v in seg["tipo_carteira"].value_counts().items()) +
      f" · {seg['cod_vendedor_carteira'].nunique()} vendedoras")
print(f"gravado: {relativo(CURATED / 'dim_cliente.parquet')}, {relativo(P.saida / 'clientes_segmentos.parquet')}, "
      f"{relativo(XLSX)}")
