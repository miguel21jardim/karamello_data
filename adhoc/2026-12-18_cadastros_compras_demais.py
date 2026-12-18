"""Investigação dos cadastros de cliente com compras demais (base para a estratégia de CRM). Excel.

Pedido (18/12/2026): na medição para o CRM, poucos cadastros concentram muitas compras (26 cadastros com
10+ compras em jul-out/2026, R$ 164 mil, 13% do faturamento identificado). Antes de segmentar clientes,
descobrir quem são: funcionária, revendedora/atacado, cadastro usado como coringa no caixa ou cliente fiel.

Fonte: lê o RAW do LinxMovimento, porque o codigo_cliente ainda não está na fato_vendas (entra na etapa 1
do plano de CRM). Exceção à regra do adhoc/README (só curated/gold), só leitura.
- Dedup igual ao transform.py: última versão de cada (CNPJ, transacao) pelo timestamp.
- Venda igual à fato_vendas: S com tipo_transacao '', S ou V; DS (devolução) e E com natureza TROCA entram
  com sinal negativo; fora cancelados, excluídos e soma_relatorio <> 'S'. Valor = valor_total.
- Compra = um documento (identificador) com pelo menos uma venda S. Código 1 = CONSUMIDOR FINAL, fora.
- Cadastro: raw LinxClientesFornec; Alterdata: data/raw/import/extracao_clientes.xlsx (atacado, vendedora
  vinculada, última compra) e extracao_vendedores.xlsx (CPF das vendedoras/funcionárias), ligados pelo CPF.

Funcionárias (CPF igual ao de uma vendedora/funcionária do Alterdata) saem da análise inteira, por decisão
do Miguel (18/12/2026): não entram nos suspeitos nem no contexto. A aba Notas informa quantas saíram.

Sinais calculados por cadastro (e a hipótese que sugerem, coluna "hipotese"):
- marcado como atacado no Alterdata, ou muitas peças por compra (>= --pecas-revenda)              -> Revenda/atacado
- compras em 3+ lojas, ou várias compras no mesmo dia                                            -> Cadastro coringa
- >= 80% das compras com a mesma vendedora                                                        -> Cadastro usado pela vendedora
- nenhum dos acima                                                                                -> Cliente frequente (confirmar)
A hipótese é um ponto de partida para a conferência com as lojas, não uma conclusão.

Saída: adhoc/saidas/2026-12-18_cadastros_compras_demais.xlsx
    Suspeitos   uma linha por cadastro com >= --min-compras compras (CPF e celular mascarados)
    Compras     cada compra desses cadastros (loja, data, hora, vendedora, peças, valor, desconto, pagamento)
    Vendedoras  suspeitos x vendedora (quantas compras cada vendedora lançou para o cadastro)
    Contexto    distribuição de compras por cliente na base toda e o peso dos suspeitos
    Notas       regras acima

Uso:
    python adhoc/2026-12-18_cadastros_compras_demais.py
    python adhoc/2026-12-18_cadastros_compras_demais.py --min-compras 8 --inicio 2026-07-01
"""
import argparse
import datetime as dt
import re
import sys
from pathlib import Path

import duckdb
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ADHOC = Path(__file__).resolve().parent
RAIZ = ADHOC.parent
NOME = "2026-12-18_cadastros_compras_demais"

ap = argparse.ArgumentParser()
ap.add_argument("--dados", default=str(RAIZ / "data"), help="pasta data/ do pipeline")
ap.add_argument("--saida", default=str(ADHOC / "saidas"), help="pasta da saída")
ap.add_argument("--min-compras", type=int, default=10, help="compras no período para entrar como suspeito")
ap.add_argument("--inicio", default="2026-07-01", help="primeiro dia do período (AAAA-MM-DD)")
ap.add_argument("--pecas-revenda", type=float, default=5.0, help="peças por compra que sugerem revenda")
args = ap.parse_args()

DADOS = Path(args.dados)
RAW = DADOS / "raw"
SAIDA = Path(args.saida)
SAIDA.mkdir(parents=True, exist_ok=True)
XLSX = SAIDA / f"{NOME}.xlsx"
INICIO = dt.date.fromisoformat(args.inicio)


def so_digitos(s):
    return "" if pd.isna(s) else re.sub(r"\D", "", str(s))


def mascara_cpf(cpf):
    d = so_digitos(cpf)
    return f"***.{d[3:6]}.{d[6:9]}-**" if len(d) == 11 else ("" if not d else "*" * len(d))


def mascara_cel(cel):
    d = so_digitos(cel)
    return f"({d[:2]}) *****-{d[-4:]}" if len(d) >= 10 else ""


# ---------- vendas por documento (raw LinxMovimento, mesmas regras da fato_vendas) ----------
con = duckdb.connect()
mov_glob = (RAW / "LinxMovimento" / "**" / "*.parquet").as_posix()
con.execute(f"""
create view mov as
select * exclude (rn) from (
    select *, row_number() over (partition by _cnpj_consulta, transacao
                                 order by try_cast(timestamp as bigint) desc) as rn
    from read_parquet('{mov_glob}', union_by_name = true)
) where rn = 1
""")
con.execute(f"""
create view itens as
with base as (
    select *, trim(operacao) as op, coalesce(trim(tipo_transacao), '') as tipo,
           trim(operacao) = 'E' and natureza_operacao ilike '%TROCA%' as eh_troca
    from mov
    where trim(cancelado) = 'N' and trim(excluido) = 'N' and trim(soma_relatorio) = 'S'
)
select _cnpj_consulta as cnpj, identificador as documento_id,
       cast(try_cast(data_documento as timestamp) as date) as data,
       trim(hora_lancamento) as hora,
       try_cast(codigo_cliente as bigint) as cod_cliente,
       try_cast(cod_vendedor as integer) as cod_vendedor,
       case when op = 'S' then 'Venda' when op = 'DS' then 'Devolução' else 'Troca' end as tipo_movimento,
       case when op in ('DS', 'E') then -1 else 1 end * try_cast(quantidade as double) as pecas,
       case when op in ('DS', 'E') then -1 else 1 end * try_cast(valor_total as double) as valor,
       case when op = 'S' then try_cast(quantidade as double) * try_cast(preco_tabela_epoca as double) end
           as valor_tabela,
       try_cast(total_dinheiro as double) as total_dinheiro, try_cast(total_cartao as double) as total_cartao,
       try_cast(total_crediario as double) as total_crediario, try_cast(total_pix as double) as total_pix
from base
where ((op = 'S' and tipo in ('', 'S', 'V')) or op = 'DS' or eh_troca)
  and cast(try_cast(data_documento as timestamp) as date) >= DATE '{INICIO}'
""")
# formas de pagamento são do documento e se repetem em cada item: max() por documento
compras = con.execute("""
select cnpj, documento_id, min(data) as data, min(hora) as hora, max(cod_cliente) as cod_cliente,
       mode(cod_vendedor) as cod_vendedor,
       sum(pecas) filter (where tipo_movimento = 'Venda') as pecas,
       sum(valor) filter (where tipo_movimento = 'Venda') as valor,
       sum(valor_tabela) as valor_tabela,
       -sum(valor) filter (where tipo_movimento <> 'Venda') as valor_devolvido_trocado,
       max(total_dinheiro) as dinheiro, max(total_cartao) as cartao,
       max(total_crediario) as crediario, max(total_pix) as pix
from itens group by all
having count(*) filter (where tipo_movimento = 'Venda') > 0
""").df()
compras["data"] = pd.to_datetime(compras["data"])
DATA_FIM = compras["data"].max()
print(f"compras (documentos com venda) de {INICIO:%d/%m/%Y} a {DATA_FIM:%d/%m/%Y}: {len(compras):,}")

# ---------- dimensões ----------
lojas = pd.read_csv(RAIZ / "ref" / "lojas.csv", dtype=str)
lojas["loja"] = lojas["codigo_loja"] + " - " + lojas["nome_loja"]
compras = compras.merge(lojas[["cnpj", "loja"]], on="cnpj", how="left")

vend = pd.read_parquet(RAW / "LinxVendedores" / "vendedores.parquet")
vend = (vend.assign(cod_vendedor=pd.to_numeric(vend["cod_vendedor"], errors="coerce"))
        .drop_duplicates("cod_vendedor")[["cod_vendedor", "nome_vendedor", "tipo_vendedor"]])
compras = compras.merge(vend[["cod_vendedor", "nome_vendedor"]], on="cod_vendedor", how="left")
compras["nome_vendedor"] = compras["nome_vendedor"].fillna("(sem vendedora)")

cli = pd.read_parquet(RAW / "LinxClientesFornec" / "clientes.parquet")
cli["cod_cliente"] = pd.to_numeric(cli["cod_cliente"], errors="coerce")
cli = cli.drop_duplicates("cod_cliente", keep="last")
cli["cpf"] = cli["doc_cliente"].map(so_digitos)

alt_cli = alt_vend = None
arq_alt = RAW / "import" / "extracao_clientes.xlsx"
if arq_alt.exists():
    print("lendo o cadastro do Alterdata (demora uns minutos)...")
    alt_cli = pd.read_excel(arq_alt, usecols=["CLI_CGC", "CLI_ATACADO", "CLI_VENDEDOR", "CLI_ULT_COMPRA",
                                              "CLI_1_COMPRA"], dtype=str)
    alt_cli["cpf"] = alt_cli["CLI_CGC"].map(so_digitos)
    alt_cli = alt_cli[alt_cli["cpf"].str.len() == 11].drop_duplicates("cpf", keep="last")
arq_vend = RAW / "import" / "extracao_vendedores.xlsx"
if arq_vend.exists():
    alt_vend = pd.read_excel(arq_vend, dtype=str)
    alt_vend["cpf"] = alt_vend["VEN_CPF"].map(so_digitos)
    alt_vend = alt_vend[alt_vend["cpf"].str.len() == 11].drop_duplicates("cpf")

# ---------- funcionárias: saem da análise (decisão de 18/12/2026) ----------
cpfs_func = set(alt_vend["cpf"]) if alt_vend is not None else set()
cod_func = set(cli.loc[cli["cpf"].isin(cpfs_func) & (cli["cpf"].str.len() == 11), "cod_cliente"].dropna())
ident = compras[compras["cod_cliente"].fillna(1) != 1].copy()
func_compras = ident["cod_cliente"].isin(cod_func)
FUNC_N, FUNC_VALOR = ident.loc[func_compras, "cod_cliente"].nunique(), ident.loc[func_compras, "valor"].sum()
ident = ident[~func_compras]
print(f"funcionárias fora da análise: {FUNC_N} cadastros, R$ {FUNC_VALOR:,.0f}")

# ---------- métricas por cliente (base toda, para contexto) ----------
meses = max((DATA_FIM - pd.Timestamp(INICIO)).days / 30.4, 1)
g = ident.groupby("cod_cliente")
porcli = pd.DataFrame({
    "compras": g.size(),
    "dias_com_compra": g["data"].nunique(),
    "valor": g["valor"].sum(),
    "pecas": g["pecas"].sum(),
    "valor_tabela": g["valor_tabela"].sum(),
    "devolvido_trocado": g["valor_devolvido_trocado"].sum(),
    "lojas": g["loja"].nunique(),
    "vendedoras": g["cod_vendedor"].nunique(),
    "primeira_compra": g["data"].min(),
    "ultima_compra": g["data"].max(),
    "crediario": g["crediario"].sum(),
})
por_dia = ident.groupby(["cod_cliente", "data"]).size()
porcli["max_compras_mesmo_dia"] = por_dia.groupby(level=0).max()
top_vend = ident.groupby(["cod_cliente", "nome_vendedor"]).size().rename("n").reset_index()
top_vend = top_vend.sort_values("n", ascending=False).drop_duplicates("cod_cliente").set_index("cod_cliente")
porcli["vendedora_principal"] = top_vend["nome_vendedor"]
porcli["pct_vendedora_principal"] = top_vend["n"] / porcli["compras"]
top_loja = ident.groupby(["cod_cliente", "loja"]).size().rename("n").reset_index()
porcli["loja_principal"] = (top_loja.sort_values("n", ascending=False)
                            .drop_duplicates("cod_cliente").set_index("cod_cliente")["loja"])
porcli["compras_por_mes"] = porcli["compras"] / meses
porcli["ticket"] = porcli["valor"] / porcli["compras"]
porcli["pecas_por_compra"] = porcli["pecas"] / porcli["compras"]
porcli["pct_desconto"] = (1 - porcli["valor"] / porcli["valor_tabela"]).where(porcli["valor_tabela"] > 0)
porcli["pct_crediario"] = (porcli["crediario"] / porcli["valor"]).where(porcli["valor"] > 0).clip(upper=1)
porcli["pct_devolvido_trocado"] = (porcli["devolvido_trocado"].fillna(0) / porcli["valor"]).where(porcli["valor"] > 0)

# ---------- suspeitos ----------
sus = porcli[porcli["compras"] >= args.min_compras].copy()
sus = sus.join(cli.set_index("cod_cliente")[["razao_cliente", "cpf", "cel_cliente", "data_cadastro",
                                             "classe_cliente", "tipo_cadastro"]], how="left")
if alt_cli is not None:
    a = alt_cli.set_index("cpf")
    sus["atacado_alterdata"] = sus["cpf"].map(a["CLI_ATACADO"]).eq("1")
    sus["vendedora_vinculada_alterdata"] = sus["cpf"].map(a["CLI_VENDEDOR"]).replace({"0": None, "None": None})
    sus["ult_compra_alterdata"] = pd.to_datetime(sus["cpf"].map(a["CLI_ULT_COMPRA"]), errors="coerce")
else:
    sus["atacado_alterdata"] = False
    sus["vendedora_vinculada_alterdata"] = None
    sus["ult_compra_alterdata"] = pd.NaT


def hipotese(r):
    if r["atacado_alterdata"] or r["pecas_por_compra"] >= args.pecas_revenda:
        return "Revenda/atacado"
    if r["lojas"] >= 3 or r["max_compras_mesmo_dia"] >= 3:
        return "Cadastro coringa"
    if r["pct_vendedora_principal"] >= 0.8:
        return "Cadastro usado pela vendedora"
    return "Cliente frequente (confirmar)"


sus["hipotese"] = sus.apply(hipotese, axis=1)
sus = sus.reset_index().sort_values("compras", ascending=False)
sus_out = pd.DataFrame({
    "cod_cliente": sus["cod_cliente"].astype("Int64"),
    "nome": sus["razao_cliente"],
    "cpf": sus["cpf"].map(mascara_cpf),
    "celular": sus["cel_cliente"].map(mascara_cel),
    "hipotese": sus["hipotese"],
    "compras": sus["compras"],
    "compras_por_mes": sus["compras_por_mes"].round(1),
    "dias_com_compra": sus["dias_com_compra"],
    "max_compras_mesmo_dia": sus["max_compras_mesmo_dia"],
    "valor": sus["valor"].round(2),
    "ticket": sus["ticket"].round(2),
    "pecas_por_compra": sus["pecas_por_compra"].round(1),
    "pct_desconto": sus["pct_desconto"],
    "pct_devolvido_trocado": sus["pct_devolvido_trocado"],
    "pct_crediario": sus["pct_crediario"],
    "lojas": sus["lojas"],
    "loja_principal": sus["loja_principal"],
    "vendedoras": sus["vendedoras"],
    "vendedora_principal": sus["vendedora_principal"],
    "pct_vendedora_principal": sus["pct_vendedora_principal"],
    "atacado_alterdata": sus["atacado_alterdata"],
    "cod_vendedora_alterdata": sus["vendedora_vinculada_alterdata"],
    "ult_compra_alterdata": sus["ult_compra_alterdata"].dt.date,
    "cadastro_microvix": pd.to_datetime(sus["data_cadastro"], errors="coerce").dt.date,
    "loja_cadastro": sus["classe_cliente"],
    "primeira_compra": sus["primeira_compra"].dt.date,
    "ultima_compra": sus["ultima_compra"].dt.date,
})

det = ident[ident["cod_cliente"].isin(sus["cod_cliente"])].merge(
    sus[["cod_cliente", "razao_cliente", "hipotese"]], on="cod_cliente")
det_out = pd.DataFrame({
    "cod_cliente": det["cod_cliente"].astype("Int64"), "nome": det["razao_cliente"], "hipotese": det["hipotese"],
    "loja": det["loja"], "data": det["data"].dt.date, "hora": det["hora"], "vendedora": det["nome_vendedor"],
    "pecas": det["pecas"], "valor": det["valor"].round(2), "valor_tabela": det["valor_tabela"].round(2),
    "pct_desconto": (1 - det["valor"] / det["valor_tabela"]).where(det["valor_tabela"] > 0),
    "dinheiro": det["dinheiro"], "cartao": det["cartao"], "crediario": det["crediario"], "pix": det["pix"],
    "documento_id": det["documento_id"],
}).sort_values(["nome", "data", "hora"])

vx = (det.pivot_table(index=["cod_cliente", "razao_cliente"], columns="nome_vendedor",
                      values="documento_id", aggfunc="count", fill_value=0).reset_index()
      .rename(columns={"razao_cliente": "nome"}))

tot_ident = ident["valor"].sum()
tot = compras.loc[~compras["cod_cliente"].isin(cod_func), "valor"].sum()
faixas = pd.cut(porcli["compras"], [0, 1, 2, 4, 9, 10_000], labels=["1", "2", "3-4", "5-9", "10+"])
ctx = (porcli.groupby(faixas.rename("compras_por_cliente"), observed=False)
       .agg(clientes=("compras", "size"), compras_no_periodo=("compras", "sum"), valor=("valor", "sum"))
       .reset_index())
ctx["pct_clientes"] = ctx["clientes"] / ctx["clientes"].sum()
ctx["pct_valor_identificado"] = ctx["valor"] / tot_ident
resumo_hip = (sus.groupby("hipotese").agg(cadastros=("cod_cliente", "size"), compras=("compras", "sum"),
                                          valor=("valor", "sum")).reset_index()
              .sort_values("valor", ascending=False))
resumo_hip["pct_valor_identificado"] = resumo_hip["valor"] / tot_ident

notas = pd.DataFrame({"Nota": [
    f"Período: {INICIO:%d/%m/%Y} a {DATA_FIM:%d/%m/%Y} ({meses:.1f} meses). Gerado em {dt.datetime.now():%d/%m/%Y %H:%M}.",
    f"Compras (documentos com venda): {len(compras):,}; com cliente identificado: {len(ident):,} "
    f"({len(ident) / len(compras):.0%}). Faturamento identificado: R$ {tot_ident:,.0f} de R$ {tot:,.0f}.",
    f"Funcionárias fora da análise (CPF igual ao de vendedora/funcionária do Alterdata): {FUNC_N} cadastros, "
    f"R$ {FUNC_VALOR:,.0f}. Os totais acima já estão sem elas.",
    f"Suspeito = cadastro com {args.min_compras} ou mais compras no período. Código 1 (CONSUMIDOR FINAL) fica fora.",
    "Fonte: raw LinxMovimento (dedup pela última versão de cada transação, regras de venda da fato_vendas), "
    "raw LinxClientesFornec, Alterdata extracao_clientes.xlsx e extracao_vendedores.xlsx (ligados pelo CPF).",
    "Compra = documento com ao menos uma venda. Valor = vendas do documento; devoluções e trocas vão à parte.",
    "Formas de pagamento: totais do documento no LinxMovimento (Pix pode vir zerado se a loja lança como cartão).",
    "Hipótese, na ordem: atacado no Alterdata ou "
    f">= {args.pecas_revenda:g} peças por compra -> Revenda/atacado; 3+ lojas ou 3+ compras no mesmo dia -> "
    "Cadastro coringa; >= 80% das compras com a mesma vendedora -> Cadastro usado pela vendedora; "
    "senão Cliente frequente (confirmar).",
    "A hipótese é ponto de partida para conferir com as lojas. CPF e celular saem mascarados.",
]})

# ---------- Excel ----------
F_CAB = Font(name="Arial", size=10, bold=True, color="FFFFFF")
F_TXT = Font(name="Arial", size=10)
FILL = PatternFill("solid", fgColor="4A2C5E")


def aba(xw, df, nome, pct=(), moeda=()):
    df.to_excel(xw, index=False, sheet_name=nome)
    ws = xw.sheets[nome]
    for j, col in enumerate(df.columns, start=1):
        c = ws.cell(row=1, column=j)
        c.font, c.fill = F_CAB, FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        fmt = "0.0%" if col in pct else ("#,##0.00" if col in moeda else None)
        for (cel,) in ws.iter_rows(min_row=2, min_col=j, max_col=j):
            cel.font = F_TXT
            if fmt:
                cel.number_format = fmt
        larg = max([len(str(col))] + [len(str(v)) for v in df[col].head(500)])
        ws.column_dimensions[get_column_letter(j)].width = min(larg + 2, 45)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


PCT = {"pct_desconto", "pct_devolvido_trocado", "pct_crediario", "pct_vendedora_principal", "pct_clientes",
       "pct_valor_identificado"}
MOEDA = {"valor", "ticket", "valor_tabela", "dinheiro", "cartao", "crediario", "pix"}
with pd.ExcelWriter(XLSX, engine="openpyxl") as xw:
    aba(xw, sus_out, "Suspeitos", PCT, MOEDA)
    aba(xw, det_out, "Compras", PCT, MOEDA)
    aba(xw, vx, "Vendedoras")
    aba(xw, resumo_hip, "Contexto", PCT, MOEDA)
    ctx.to_excel(xw, index=False, sheet_name="Contexto", startrow=len(resumo_hip) + 3)
    aba(xw, notas, "Notas")

print(f"cadastros com {args.min_compras}+ compras: {len(sus)} | R$ {sus['valor'].sum():,.0f} "
      f"({sus['valor'].sum() / tot_ident:.1%} do faturamento identificado)")
print(resumo_hip.to_string(index=False))
print(f"saída: {XLSX}")
