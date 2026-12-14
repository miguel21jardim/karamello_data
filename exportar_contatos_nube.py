"""Gera o CSV de contatos para importar no Nuvem Marketing (Nuvemshop) a partir da base de clientes do ERP.

Uso (da raiz do repositório):
    python exportar_contatos_nube.py
    python exportar_contatos_nube.py --atualizar                  # baixa de novo o LinxClientesFornec antes
    python exportar_contatos_nube.py --nuvem contatos-da-nuvemshop-AAAAMMDD.csv
                                     # exclui quem recusou marketing na Nuvemshop (tn_accepts_marketing=false)

Entradas:
    data/raw/LinxClientesFornec/clientes.parquet   cadastro do Microvix (fonte principal do e-mail)
    data/raw/import/extracao_clientes.xlsx         cadastro do Alterdata (e-mail reserva, loja e última compra)
    data/raw/LinxMovimento/                        vendas do Microvix (última compra e loja)

Saída em data/gold/marketing_nube/ (sobrescreve no mesmo dia):
    contatos_nube_AAAA-MM-DD.csv     UTF-8, separado por vírgula, pronto para upload.
                                     NÃO abrir e salvar no Excel: o Excel em português grava com ";".
    exclusoes_AAAA-MM-DD.xlsx        cada cadastro descartado com o motivo, e um resumo

Regras (proposta "base de clientes para o Nuvem Marketing", dez/2026):
    - e-mail do Microvix; se não for válido, o do Alterdata (casando por CPF/CNPJ)
    - corrige erros comuns de domínio (gmai.com -> gmail.com etc.) e exclui e-mails falsos,
      descartáveis, gerados automaticamente (nome + timestamp) e internos (listas abaixo)
    - exclui pessoa jurídica; um contato por e-mail (fica o de compra mais recente)
    - loja e data da última compra: a mais recente entre Microvix e Alterdata
    - base legal: legítimo interesse, inclusive clientes com mais de 2 anos sem compra
"""
import argparse
import datetime as dt
import re
import sys

import pandas as pd

from caminhos import RAW, pasta_relatorio, relativo

# ---------- listas de e-mail (editar aqui) ----------
CORRECOES_DOMINIO = {
    "gmai.com": "gmail.com", "gmial.com": "gmail.com", "gmil.com": "gmail.com", "gamil.com": "gmail.com",
    "gamail.com": "gmail.com", "gmal.com": "gmail.com", "gmsil.com": "gmail.com", "gmail.om": "gmail.com",
    "gmail.vom": "gmail.com", "gmail.con": "gmail.com", "gmail.coma": "gmail.com", "gmail.co": "gmail.com",
    "gmail.com.com": "gmail.com", "gmail.com.br": "gmail.com", "gmail": "gmail.com",
    "hotmai.com": "hotmail.com", "hotmal.com": "hotmail.com", "htomail.com": "hotmail.com",
    "hotmsil.com": "hotmail.com", "hotmail.om": "hotmail.com", "htmail.com": "hotmail.com",
    "homail.com": "hotmail.com", "gotmail.com": "hotmail.com", "hotmail.co": "hotmail.com",
    "yaho.com.br": "yahoo.com.br", "yahoo.com.com.br": "yahoo.com.br", "outllok.com": "outlook.com",
    "icloud.coml": "icloud.com", "lcoud.com": "icloud.com", "ivloud.com": "icloud.com",
    "bol.co.br": "bol.com.br", "ig.com": "ig.com.br",
}
# placeholder do cadastro e domínios descartáveis / de teste
DOMINIOS_FALSOS = {
    "email.com", "uorak.com", "kaksjhdh.site", "prohisi.store", "mainkask.site", "aa.com",
    "gwshare.com", "aganseo.com", "tmpbox.net",
}
DOMINIOS_INTERNOS = {"karamellorio.com.br"}
EMAILS_FALSOS = {"jr@gmail.com"}
# e-mails gerados automaticamente: nome + timestamp Unix de 10 dígitos (ex.: agatha.borges.1733239131@gmail.com).
# São ~9 mil "clientes" do e-commerce com compra em dez/2024-jan/2025, junto com os domínios descartáveis.
RX_GERADO = r"^[a-z._]+?(1[67]\d{8})+$"
RX_EMAIL = re.compile(r"^[a-z0-9._%+\-]+@[a-z0-9\-]+(\.[a-z0-9\-]+)*\.[a-z]{2,}$")

# Filiais do Alterdata -> nome da loja hoje
FILIAIS_ALTERDATA = {
    1: "Estoque central", 2: "Outlet", 3: "Caxias", 4: "Centro", 5: "Atacado", 6: "Ilha", 7: "Nilo",
    8: "Norte", 9: "Nova Iguaçu", 10: "Bangu", 11: "Rio Sul", 12: "Tijuca", 13: "E-commerce", 15: "Méier",
    16: "E-commerce", 17: "Caxias", 18: "Centro", 19: "Nova Iguaçu", 20: "Tijuca", 22: "Caxias",
    23: "E-commerce",
}
# CNPJ do Microvix -> loja (a Matriz é o e-commerce)
LOJAS_MICROVIX = {
    "50786467000187": "E-commerce", "61068275000402": "Bangu", "61068275000313": "Caxias",
    "61068275000151": "Ilha", "61068275000232": "Méier", "61068275000585": "Nova Iguaçu",
    "61068275000747": "Tijuca",
}
FAIXAS = [(180, "Compra até 6m"), (365, "Compra 6-12m"), (730, "Compra 1-2 anos")]


# ---------- e-mail ----------
def limpar_email(serie: pd.Series) -> pd.DataFrame:
    """Devolve email (normalizado/corrigido) e situacao para cada linha."""
    s = serie.astype("string").str.strip().str.lower()
    s = s.str.replace(r"[\s,;]+$", "", regex=True).str.rstrip(".")
    local = s.str.split("@").str[0]
    dominio = s.str.split("@").str[-1]
    corrigido = dominio.map(CORRECOES_DOMINIO)
    um_arroba = s.str.count("@").eq(1).fillna(False).astype(bool)
    email = (local + "@" + corrigido.fillna(dominio)).where(um_arroba, s)
    dom_final = email.str.split("@").str[-1]

    tem = (s.notna() & s.str.len().gt(0)).fillna(False).astype(bool)
    ok = email.str.match(RX_EMAIL).fillna(False).astype(bool)
    falso = (dom_final.isin(DOMINIOS_FALSOS) | email.isin(EMAILS_FALSOS)).fillna(False).astype(bool)
    gerado = local.str.match(RX_GERADO).fillna(False).astype(bool)
    interno = (dom_final.isin(DOMINIOS_INTERNOS)
               | (local.str.match(r"^kara") & dom_final.str.startswith("yahoo"))).fillna(False).astype(bool)

    situacao = pd.Series("sem e-mail", index=s.index, dtype="object")
    situacao[tem] = "sintaxe inválida"
    situacao[tem & ok] = "válido"
    situacao[tem & ok & corrigido.notna().to_numpy()] = "válido (domínio corrigido)"
    situacao[tem & ok & gerado] = "e-mail gerado automaticamente (nome + timestamp)"
    situacao[tem & ok & falso] = "e-mail falso ou descartável"
    situacao[tem & ok & interno] = "e-mail interno da Karamello"
    return pd.DataFrame({"email": email, "situacao": situacao})


VALIDOS = {"válido", "válido (domínio corrigido)"}


def so_digitos(serie: pd.Series) -> pd.Series:
    return serie.astype("string").str.replace(r"\D", "", regex=True)


# ---------- entradas ----------
def ler_microvix(atualizar: bool) -> pd.DataFrame:
    if atualizar:
        from verificar_clientes import carregar_clientes_microvix
        return carregar_clientes_microvix(True)
    return pd.read_parquet(RAW / "LinxClientesFornec" / "clientes.parquet")


def ler_alterdata() -> pd.DataFrame:
    pasta = RAW / "import"
    arq = next((p for p in (pasta / "extracao_clientes.xlsx", pasta / "extracao_clientes.csv") if p.exists()), None)
    if arq is None:
        print("  aviso: cadastro do Alterdata não encontrado; seguindo só com o Microvix")
        return pd.DataFrame(columns=["doc", "email_alt", "sit_alt", "ult_alt", "loja_alt"])
    cols = ["CLI_CGC", "CLI_EMAIL", "CLI_ULT_COMPRA", "CLI_FILIAL"]
    df = pd.read_excel(arq, usecols=cols) if arq.suffix == ".xlsx" else pd.read_csv(arq, usecols=cols)
    e = limpar_email(df["CLI_EMAIL"])
    out = pd.DataFrame({
        "doc": so_digitos(df["CLI_CGC"]),
        "email_alt": e["email"], "sit_alt": e["situacao"],
        "ult_alt": pd.to_datetime(df["CLI_ULT_COMPRA"], errors="coerce"),
        "loja_alt": pd.to_numeric(df["CLI_FILIAL"], errors="coerce").map(FILIAIS_ALTERDATA),
    })
    out = out[out["doc"].str.len().gt(0).fillna(False)]
    return out.sort_values("ult_alt").drop_duplicates("doc", keep="last")


def ultima_compra_microvix() -> pd.DataFrame:
    arquivos = sorted((RAW / "LinxMovimento").glob("*/*.parquet"))
    cols = ["cnpj_emp", "codigo_cliente", "data_documento", "operacao", "tipo_transacao", "cancelado", "excluido"]
    partes = []
    for a in arquivos:
        p = pd.read_parquet(a, columns=cols)
        p = p[(p["cancelado"] == "N") & (p["excluido"] == "N")
              & (p["operacao"].str.strip() == "S") & p["tipo_transacao"].isin([" ", "V", "J"])]
        partes.append(p[["cnpj_emp", "codigo_cliente", "data_documento"]])
    if not partes:
        return pd.DataFrame(columns=["ult_mvx", "loja_mvx"])
    m = pd.concat(partes, ignore_index=True)
    m["dt"] = pd.to_datetime(m["data_documento"], errors="coerce")
    m = m.sort_values("dt").drop_duplicates("codigo_cliente", keep="last")
    return pd.DataFrame({"ult_mvx": m["dt"].to_numpy(), "loja_mvx": m["cnpj_emp"].map(LOJAS_MICROVIX).to_numpy()},
                        index=m["codigo_cliente"].astype("string").to_numpy())


def ler_recusas_nuvem(caminho) -> set:
    if caminho is None:
        return set()
    for enc in ("utf-8-sig", "cp1252"):
        try:
            n = pd.read_csv(caminho, sep=None, engine="python", dtype=str, encoding=enc)
            break
        except UnicodeDecodeError:
            continue
    col = "tn_accepts_marketing"
    if col not in n.columns:
        print(f"  aviso: {col} não está no arquivo da Nuvemshop; nenhuma recusa aplicada")
        return set()
    recusa = n[n[col].str.strip().str.lower().eq("false").fillna(False)]
    return set(recusa["Email"].str.strip().str.lower())


# ---------- montagem ----------
def titulo(texto) -> str:
    if pd.isna(texto):
        return ""
    minusc = {"da", "de", "do", "das", "dos", "e"}
    palavras = re.sub(r"\s+", " ", str(texto)).strip().lower().split(" ")
    return " ".join(p if (i and p in minusc) else p.capitalize() for i, p in enumerate(palavras))


def faixa_recencia(dias) -> str:
    if pd.isna(dias):
        return "Compra sem data"
    for limite, rotulo in FAIXAS:
        if dias <= limite:
            return rotulo
    return "Compra +2 anos"



def montar(mvx: pd.DataFrame, alt: pd.DataFrame, vendas: pd.DataFrame, recusas: set, hoje: pd.Timestamp):
    e = limpar_email(mvx["email_cliente"])
    b = pd.DataFrame({
        "cod_cliente": mvx["cod_cliente"].astype("string"),
        "doc": so_digitos(mvx["doc_cliente"]),
        "tipo": mvx["tipo_cliente"],
        "razao": mvx["razao_cliente"],
        "cidade": mvx["cidade_cliente"],
        "nascimento": pd.to_datetime(mvx["data_nascimento"], errors="coerce"),
        "email_mvx": e["email"], "sit_mvx": e["situacao"],
    })
    b = b.merge(alt, on="doc", how="left").join(vendas, on="cod_cliente")

    usa_mvx = b["sit_mvx"].isin(VALIDOS)
    usa_alt = ~usa_mvx & b["sit_alt"].isin(VALIDOS)
    b["email"] = b["email_mvx"].where(usa_mvx, b["email_alt"].where(usa_alt))
    b["fonte_email"] = pd.Series("Microvix", index=b.index).where(usa_mvx, pd.Series("Alterdata", index=b.index).where(usa_alt))

    # última compra e loja: a mais recente entre Microvix e Alterdata
    mvx_mais_nova = b["ult_mvx"].notna() & (b["ult_alt"].isna() | (b["ult_mvx"] >= b["ult_alt"]))
    b["ultima_compra"] = b["ult_mvx"].where(mvx_mais_nova, b["ult_alt"])
    b["loja"] = b["loja_mvx"].where(mvx_mais_nova, b["loja_alt"])

    b["motivo"] = None
    b.loc[b["email"].isna(), "motivo"] = b["sit_mvx"]
    b.loc[b["motivo"].isna() & b["tipo"].eq("J").fillna(False), "motivo"] = "pessoa jurídica"
    b.loc[b["motivo"].isna() & b["email"].isin(recusas), "motivo"] = "recusou marketing na Nuvemshop"

    ok = b[b["motivo"].isna()].sort_values("ultima_compra", na_position="first")
    dup = ok.duplicated("email", keep="last")
    b.loc[ok.index[dup], "motivo"] = "e-mail repetido (fica o cadastro de compra mais recente)"
    ok = ok[~dup]

    nomes = ok["razao"].map(titulo).str.split(" ", n=1)
    dias = (hoje - ok["ultima_compra"]).dt.days
    canal = ok["loja"].map(lambda l: "E-commerce" if l == "E-commerce" else ("Loja física" if isinstance(l, str) else ""))
    nasc = ok["nascimento"].where(ok["nascimento"].dt.year >= 1920)
    recencia = dias.map(faixa_recencia)
    interesses = [", ".join(x for x in (f"Loja {l}" if isinstance(l, str) else "", r) if x)
                  for l, r in zip(ok["loja"], recencia)]
    saida = pd.DataFrame({
        "email": ok["email"],
        "nome": nomes.str[0].fillna(""),
        "sobrenome": nomes.str[1].fillna(""),
        "cidade": ok["cidade"].map(titulo),
        "data_nascimento": nasc.dt.strftime("%d/%m/%Y").fillna(""),
        "loja": ok["loja"].fillna(""),
        "canal": canal,
        "ultima_compra": ok["ultima_compra"].dt.strftime("%d/%m/%Y").fillna(""),
        "faixa_recencia": recencia,
        "interesses": interesses,
    }).sort_values("email")

    excl = b[b["motivo"].notna()][["cod_cliente", "doc", "razao", "email_mvx", "email_alt", "motivo"]]
    excl = excl.rename(columns={"razao": "nome", "email_mvx": "email_microvix", "email_alt": "email_alterdata"})
    return saida, excl, b


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--atualizar", action="store_true", help="baixa de novo o cadastro do Microvix (LinxClientesFornec)")
    ap.add_argument("--nuvem", help="exportação de contatos do Nuvem Marketing (CSV) para excluir quem recusou marketing")
    ap.add_argument("--data", help="data de referência AAAA-MM-DD (padrão: hoje)")
    args = ap.parse_args(argv)
    hoje = pd.Timestamp(args.data) if args.data else pd.Timestamp(dt.date.today())

    print("Lendo cadastro do Microvix...")
    mvx = ler_microvix(args.atualizar)
    print("Lendo cadastro do Alterdata (pode levar 1-2 minutos)...")
    alt = ler_alterdata()
    print("Lendo vendas do Microvix...")
    vendas = ultima_compra_microvix()
    recusas = ler_recusas_nuvem(args.nuvem)

    saida, excl, base = montar(mvx, alt, vendas, recusas, hoje)

    pasta = pasta_relatorio("marketing_nube")
    sufixo = hoje.strftime("%Y-%m-%d")
    arq_csv = pasta / f"contatos_nube_{sufixo}.csv"
    saida.to_csv(arq_csv, index=False, encoding="utf-8", quoting=1)  # QUOTE_ALL

    resumo = pd.concat([
        pd.DataFrame({"item": ["cadastros no Microvix", "contatos no CSV"], "qtd": [len(base), len(saida)]}),
        excl["motivo"].value_counts().rename_axis("item").reset_index(name="qtd"),
        saida["faixa_recencia"].value_counts().rename_axis("item").reset_index(name="qtd")
        .assign(item=lambda d: "CSV: " + d["item"]),
        saida["loja"].replace("", "(sem loja)").value_counts().rename_axis("item").reset_index(name="qtd")
        .assign(item=lambda d: "CSV: loja " + d["item"]),
    ], ignore_index=True)
    arq_xlsx = pasta / f"exclusoes_{sufixo}.xlsx"
    with pd.ExcelWriter(arq_xlsx) as xw:
        resumo.to_excel(xw, sheet_name="Resumo", index=False)
        # placeholder email@email.com são ~118 mil linhas: vão numa aba própria só com o código
        grande = excl["motivo"].eq("e-mail falso ou descartável") & excl["email_microvix"].eq("email@email.com")
        excl[~grande].to_excel(xw, sheet_name="Exclusões", index=False)
        excl[grande][["cod_cliente", "nome"]].to_excel(xw, sheet_name="email@email.com", index=False)

    print(resumo.to_string(index=False))
    print(f"\nCSV:        {relativo(arq_csv)}  ({len(saida):,} contatos)".replace(",", "."))
    print(f"Exclusões:  {relativo(arq_xlsx)}")
    print("Lembrete: suba o CSV direto no Nuvem Marketing, sem abrir e salvar no Excel.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
