"""Verifica quais clientes do arquivo legado já existem no Microvix.

Uso:
    python verificar_clientes.py              # usa o cadastro do Microvix já baixado (se houver)
    python verificar_clientes.py --atualizar  # baixa de novo o LinxClientesFornec antes de comparar

Entrada:  data/raw/import/extracao_clientes.(xlsx|xls|csv)
Cache:    data/raw/LinxClientesFornec/clientes.parquet
Saída:    data/import/verificacao/
            resumo.txt
            ja_no_microvix.csv      -> não precisam subir
            nao_encontrados.csv     -> candidatos à importação
            sem_documento_valido.csv
            duplicados_no_arquivo.csv
"""
import argparse
import datetime as dt
import re
from pathlib import Path

import pandas as pd
import yaml

from client import MicrovixClient

CFG = yaml.safe_load(Path("config.yaml").read_text(encoding="utf-8"))
DATA = Path(CFG.get("pasta_dados", "data"))
PASTA_ENTRADA = DATA / "raw" / "import"
NOME_ENTRADA = "extracao_clientes"
CACHE_MICROVIX = DATA / "raw" / "LinxClientesFornec" / "clientes.parquet"
SAIDA = DATA / "import" / "verificacao"
LIMITE_POR_CHAMADA = 5000


# ---------- documento (CPF/CNPJ) ----------
def so_digitos(valor) -> str:
    if pd.isna(valor):
        return ""
    return re.sub(r"\D", "", str(valor))


def cpf_valido(cpf: str) -> bool:
    if len(cpf) != 11 or cpf == cpf[0] * 11:
        return False
    for n in (9, 10):
        soma = sum(int(cpf[i]) * (n + 1 - i) for i in range(n))
        dig = (soma * 10 % 11) % 10
        if dig != int(cpf[n]):
            return False
    return True


def cnpj_valido(cnpj: str) -> bool:
    if len(cnpj) != 14 or cnpj == cnpj[0] * 14:
        return False
    pesos1 = [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]
    pesos2 = [6] + pesos1
    for pesos, pos in ((pesos1, 12), (pesos2, 13)):
        resto = sum(int(cnpj[i]) * p for i, p in enumerate(pesos)) % 11
        dig = 0 if resto < 2 else 11 - resto
        if dig != int(cnpj[pos]):
            return False
    return True


def normalizar_doc(valor, tipo=None) -> str:
    """Só dígitos, recompondo zeros à esquerda perdidos (ex.: CPF lido como número no Excel)."""
    d = so_digitos(valor)
    if not d:
        return ""
    if str(tipo).strip().upper() == "J" or len(d) > 11:
        return d.zfill(14)
    return d.zfill(11)


def doc_valido(doc: str) -> bool:
    return cpf_valido(doc) if len(doc) == 11 else cnpj_valido(doc)


# ---------- leitura do arquivo legado ----------
def ler_legado() -> pd.DataFrame:
    candidatos = sorted(PASTA_ENTRADA.glob(f"{NOME_ENTRADA}.*"))
    if not candidatos:
        raise SystemExit(f"Não encontrei {NOME_ENTRADA}.* em {PASTA_ENTRADA}")
    arq = candidatos[0]
    print(f"Lendo {arq} ...")
    if arq.suffix.lower() == ".csv":
        df = pd.read_csv(arq, dtype=str, sep=None, engine="python", encoding_errors="replace")
    else:
        df = pd.read_excel(arq, dtype=str)  # dtype=str preserva zeros à esquerda
    print(f"  {len(df):,} linhas".replace(",", "."))
    return df


# ---------- cadastro do Microvix ----------
def baixar_clientes_microvix() -> pd.DataFrame:
    cli = MicrovixClient(CFG["chave"], CFG["url"])
    cnpj = CFG["cnpjs"][0]  # cadastro de clientes é do portal
    lotes, ts = [], 0
    while True:
        df = cli.chamar(
            "LinxClientesFornec",
            cnpjEmp=cnpj,
            data_inicial="1900-01-01",
            data_fim=dt.date.today().isoformat(),
            timestamp=ts,
        )
        if df.empty:
            break
        df.columns = [c.lower() for c in df.columns]
        lotes.append(df)
        ts = int(pd.to_numeric(df["timestamp"]).max())
        print(f"  LinxClientesFornec lote {len(lotes)}: {len(df)} registros (timestamp {ts})")
        if len(df) < LIMITE_POR_CHAMADA:
            break
    todos = pd.concat(lotes, ignore_index=True) if lotes else pd.DataFrame()
    if not todos.empty:
        # mesmo cliente pode voltar em mais de um lote; fica a versão mais recente
        todos = (todos.assign(_ts=pd.to_numeric(todos["timestamp"]))
                      .sort_values("_ts").drop_duplicates("cod_cliente", keep="last")
                      .drop(columns="_ts"))
    CACHE_MICROVIX.parent.mkdir(parents=True, exist_ok=True)
    todos.to_parquet(CACHE_MICROVIX, index=False)
    print(f"  {len(todos):,} cadastros salvos em {CACHE_MICROVIX}".replace(",", "."))
    return todos


def carregar_clientes_microvix(atualizar: bool) -> pd.DataFrame:
    if CACHE_MICROVIX.exists() and not atualizar:
        print(f"Usando cadastro já baixado: {CACHE_MICROVIX} (use --atualizar para baixar de novo)")
        return pd.read_parquet(CACHE_MICROVIX)
    print("Baixando cadastro de clientes do Microvix ...")
    return baixar_clientes_microvix()


# ---------- comparação ----------
def salvar(df: pd.DataFrame, nome: str) -> None:
    # ; e utf-8-sig para o Excel abrir com acentos e sem quebrar colunas
    df.to_csv(SAIDA / nome, index=False, sep=";", encoding="utf-8-sig")


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--atualizar", action="store_true", help="baixa de novo o cadastro do Microvix")
    args = ap.parse_args()

    legado = ler_legado()
    mvx = carregar_clientes_microvix(args.atualizar)

    legado["doc_norm"] = [normalizar_doc(d, t) for d, t in zip(legado["CLI_CGC"], legado["CLI_TIPO"])]
    legado["doc_valido"] = legado["doc_norm"].map(lambda d: bool(d) and doc_valido(d))

    mvx_docs = (mvx.assign(doc_norm=mvx["doc_cliente"].map(so_digitos))
                   .query("doc_norm != ''")
                   [["doc_norm", "cod_cliente", "nome_cliente", "ativo"]]
                   .drop_duplicates("doc_norm")
                   .rename(columns={"cod_cliente": "mvx_cod_cliente",
                                    "nome_cliente": "mvx_nome_cliente",
                                    "ativo": "mvx_ativo"}))

    sem_doc = legado[~legado["doc_valido"]]
    validos = legado[legado["doc_valido"]]

    dup_mask = validos.duplicated("doc_norm", keep=False)
    duplicados = validos[dup_mask].sort_values("doc_norm")
    unicos = validos.drop_duplicates("doc_norm", keep="first")

    cruzado = unicos.merge(mvx_docs, on="doc_norm", how="left", indicator=True)
    ja_existem = cruzado[cruzado["_merge"] == "both"].drop(columns="_merge")
    nao_encontrados = cruzado[cruzado["_merge"] == "left_only"].drop(
        columns=["_merge", "mvx_cod_cliente", "mvx_nome_cliente", "mvx_ativo"])

    SAIDA.mkdir(parents=True, exist_ok=True)
    salvar(ja_existem, "ja_no_microvix.csv")
    salvar(nao_encontrados, "nao_encontrados.csv")
    salvar(sem_doc, "sem_documento_valido.csv")
    salvar(duplicados, "duplicados_no_arquivo.csv")

    f = lambda n: f"{n:>10,}".replace(",", ".")
    resumo = "\n".join([
        f"Verificação de clientes — {dt.datetime.now():%d/%m/%Y %H:%M}",
        f"Linhas no arquivo legado ............ {f(len(legado))}",
        f"  sem CPF/CNPJ válido ............... {f(len(sem_doc))}",
        f"  com documento válido .............. {f(len(validos))}",
        f"    linhas com documento repetido ... {f(len(duplicados))}",
        f"    documentos únicos ............... {f(len(unicos))}",
        f"      já no Microvix ................ {f(len(ja_existem))}",
        f"      não encontrados (a importar) .. {f(len(nao_encontrados))}",
        f"Cadastros no Microvix ............... {f(len(mvx))}",
        f"Arquivos em: {SAIDA}",
    ])
    (SAIDA / "resumo.txt").write_text(resumo, encoding="utf-8")
    print("\n" + resumo)


if __name__ == "__main__":
    main()
