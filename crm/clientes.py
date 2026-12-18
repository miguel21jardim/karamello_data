"""Etapa 2 do CRM: dim_cliente (uma linha por cadastro do Microvix) com contato normalizado e flags.

Funções puras sobre DataFrames (testadas em tests/test_crm.py); a leitura dos arquivos fica no crm_clientes.py.

Flags que tiram a cliente do CRM (coluna motivo_fora; vazia = participa):
    consumidor_final  código 1, CPF 222.222.222-22 ou nome "CONSUMIDOR"
    funcionaria       CPF igual ao de uma vendedora/funcionária do Alterdata ou marcada em ref/crm_ajustes.csv
                      (decisão do Miguel em 18/12/2026). Nome não serve: as vendedoras do Microvix têm só
                      nome e sobrenome ("ANA CRISTINA") e o nome bateria com dezenas de clientes.
    coringa           marcada em ref/crm_ajustes.csv (cadastro usado no lugar do consumidor final)
    optout            está em ref/crm_optout.csv (pediu para não receber)
Revendedora não sai do CRM: vira segmento próprio. Vem de ref/crm_ajustes.csv (confirmada pela loja). A marca de
atacado do Alterdata só conta se revendedora_por_atacado_alterdata = true no crm.yaml (está em 18 mil cadastros e
em 1 de cada 4 clientes recentes; falta confirmar o que significa). "nao_revendedora" desfaz a marca.
"""
import re
import unicodedata

import pandas as pd

TIPOS_AJUSTE = {"funcionaria", "coringa", "revendedora", "nao_revendedora"}
_RE_EMAIL = re.compile(r"^[^@\s]+@[^@\s]+\.[a-z]{2,}$")
_RE_EMAIL_GERADO = re.compile(r"\.\d{10}@")  # nome.sobrenome.1733239131@ (clientes falsos do e-commerce)


def so_digitos(v) -> str:
    return "" if v is None or (not isinstance(v, str) and pd.isna(v)) else re.sub(r"\D", "", str(v))


def sem_acento(v) -> str:
    s = "" if v is None or (not isinstance(v, str) and pd.isna(v)) else str(v)
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    return " ".join(s.upper().split())


def normalizar_celular(v) -> str:
    """Celular brasileiro com DDD, 11 dígitos (ex.: 21987654321), ou '' se não for celular válido.

    Tira o 55 e o 0 da frente; celular antigo de 10 dígitos (sem o 9) ganha o 9 quando começa com 6-9.
    """
    d = so_digitos(v)
    if len(d) in (12, 13) and d.startswith("55"):
        d = d[2:]
    d = d.lstrip("0")
    if len(d) == 10 and d[2] in "6789":
        d = d[:2] + "9" + d[2:]
    if len(d) != 11 or d[2] != "9" or len(set(d[3:])) <= 1 or d[:2] in ("00", "10"):
        return ""
    return d


def email_valido(v, invalidos=(), dominios=()) -> bool:
    e = "" if v is None or (not isinstance(v, str) and pd.isna(v)) else str(v).strip().lower()
    if not e or not _RE_EMAIL.match(e) or e in {x.lower() for x in invalidos}:
        return False
    if e.split("@")[1] in {x.lower() for x in dominios} or _RE_EMAIL_GERADO.search(e):
        return False
    return True


def montar_dim_cliente(cad: pd.DataFrame, alt_cli: pd.DataFrame | None, cpfs_funcionarias: set,
                       ajustes: pd.DataFrame, optout: pd.DataFrame,
                       hoje: pd.Timestamp, params) -> pd.DataFrame:
    """cad: raw LinxClientesFornec. alt_cli: Alterdata (CLI_CGC, CLI_ATACADO, CLI_ULT_COMPRA, CLI_VENDEDOR,
    CLI_FILIAL) ou None. ajustes: cod_cliente, tipo. optout: cod_cliente."""
    c = cad.copy()
    c["cod_cliente"] = pd.to_numeric(c["cod_cliente"], errors="coerce").astype("Int64")
    c = c.dropna(subset=["cod_cliente"])
    if "timestamp" in c:
        c = c.assign(_ts=pd.to_numeric(c["timestamp"], errors="coerce")).sort_values("_ts")
    c = c.drop_duplicates("cod_cliente", keep="last")

    nome = c["razao_cliente"].where(c["razao_cliente"].notna() & (c["razao_cliente"].astype(str).str.strip() != ""),
                                    c.get("nome_cliente"))
    d = pd.DataFrame({"cod_cliente": c["cod_cliente"].values,
                      "nome": nome.astype("string").str.strip().str.title().values,
                      "cpf": c["doc_cliente"].map(so_digitos).values})
    cel = c["cel_cliente"].map(normalizar_celular)
    fone = c["fone_cliente"].map(normalizar_celular) if "fone_cliente" in c else ""
    d["celular"] = cel.where(cel != "", fone).values
    d["tem_whatsapp"] = d["celular"] != ""
    d["email"] = c["email_cliente"].astype("string").str.strip().str.lower().values
    d["email_valido"] = [email_valido(e, params.emails_invalidos, params.dominios_invalidos) for e in d["email"]]
    nasc = pd.to_datetime(c["data_nascimento"], errors="coerce").values
    d["data_nascimento"] = pd.Series(nasc).where(pd.Series(nasc).dt.year.between(1930, hoje.year - 12)).values
    d["mes_aniversario"] = pd.Series(d["data_nascimento"]).dt.month.astype("Int64").values
    d["dia_aniversario"] = pd.Series(d["data_nascimento"]).dt.day.astype("Int64").values
    d["sexo"] = c["sexo"].astype("string").str.strip().str.upper().values if "sexo" in c else pd.NA
    d["bairro"] = c["bairro_cliente"].astype("string").str.strip().str.title().values
    d["cidade"] = c["cidade_cliente"].astype("string").str.strip().str.title().values
    d["loja_cadastro"] = c["classe_cliente"].astype("string").str.strip().values if "classe_cliente" in c else pd.NA
    d["data_cadastro"] = pd.to_datetime(c["data_cadastro"], errors="coerce").values

    # Alterdata pelo CPF
    d["ult_compra_alterdata"] = pd.NaT
    d["atacado_alterdata"] = False
    d["vendedora_alterdata"] = pd.NA
    if alt_cli is not None and len(alt_cli):
        a = alt_cli.assign(cpf=alt_cli["CLI_CGC"].map(so_digitos))
        a = a[a["cpf"].str.len() == 11]
        a = a.assign(_u=pd.to_datetime(a["CLI_ULT_COMPRA"], errors="coerce")).sort_values("_u")
        a = a.drop_duplicates("cpf", keep="last").set_index("cpf")
        d["ult_compra_alterdata"] = d["cpf"].map(a["_u"])
        d["atacado_alterdata"] = d["cpf"].map(a["CLI_ATACADO"].astype(str).str.strip()).eq("1")
        vend = a["CLI_VENDEDOR"].astype("string").str.strip().replace({"0": pd.NA, "": pd.NA, "None": pd.NA})
        d["vendedora_alterdata"] = d["cpf"].map(vend)

    # flags
    aj = ajustes.assign(cod_cliente=pd.to_numeric(ajustes["cod_cliente"], errors="coerce").astype("Int64"),
                        tipo=ajustes["tipo"].astype(str).str.strip().str.lower())
    desconhecidos = set(aj["tipo"]) - TIPOS_AJUSTE
    if desconhecidos:
        raise ValueError(f"ref/crm_ajustes.csv: tipo desconhecido: {', '.join(sorted(desconhecidos))} "
                         f"(use {', '.join(sorted(TIPOS_AJUSTE))})")
    marcado = {t: set(aj.loc[aj["tipo"] == t, "cod_cliente"].dropna()) for t in TIPOS_AJUSTE}
    opt = set(pd.to_numeric(optout["cod_cliente"], errors="coerce").dropna().astype(int))

    nome_norm = d["nome"].map(sem_acento)
    d["consumidor_final"] = (d["cod_cliente"] == 1) | (d["cpf"] == "22222222222") | nome_norm.str.contains("CONSUMIDOR")
    d["funcionaria"] = ((d["cpf"].isin(cpfs_funcionarias) & (d["cpf"].str.len() == 11))
                        | d["cod_cliente"].isin(marcado["funcionaria"]))
    d["coringa"] = d["cod_cliente"].isin(marcado["coringa"])
    d["optout"] = d["cod_cliente"].isin(opt)
    pelo_atacado = d["atacado_alterdata"] if params.revendedora_por_atacado_alterdata else False
    d["revendedora"] = ((pelo_atacado | d["cod_cliente"].isin(marcado["revendedora"]))
                        & ~d["cod_cliente"].isin(marcado["nao_revendedora"]))
    motivo = pd.Series(pd.NA, index=d.index, dtype="string")
    for flag in ["optout", "coringa", "funcionaria", "consumidor_final"]:  # o último vence
        motivo = motivo.mask(d[flag], flag)
    d["motivo_fora"] = motivo
    return d.reset_index(drop=True)
