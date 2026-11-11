"""Converte os clientes não encontrados no Microvix para a planilha de importação.

Uso:
    python importar_clientes.py

Entrada:  data/import/verificacao/nao_encontrados.csv   (gerado pelo verificar_clientes.py)
Modelo:   ref/ModeloImportacaoCliente.xlsx              (baixado do Microvix, CRM > Importação de Clientes)
Saída:    data/import/microvix/
            clientes_TESTE_10.xlsx   -> importe este primeiro e confira no CRM
            clientes_importacao.xlsx -> o restante
            avisos.csv               -> campos que ficaram vazios/foram descartados e por quê
"""
import datetime as dt
import json
import re
import unicodedata
import urllib.request
from pathlib import Path

import openpyxl
import pandas as pd
import yaml

CFG = yaml.safe_load(Path("config.yaml").read_text(encoding="utf-8"))
DATA = Path(CFG.get("pasta_dados", "data"))
ENTRADA = DATA / "import" / "verificacao" / "nao_encontrados.csv"
MODELO = Path("ref") / "ModeloImportacaoCliente.xlsx"
CACHE_IBGE = Path("ref") / "municipios_ibge.csv"
SAIDA = DATA / "import" / "microvix"
QTD_TESTE = 10

# Tipo no Microvix: C=Cliente, F=Fornecedor, A=Ambos, P=Prospect.
# Atenção: o "F" do CLI_TIPO do Alterdata é Pessoa Física, NÃO fornecedor.
TIPO_MICROVIX = "C"

avisos: list[dict] = []


def avisar(doc, campo, valor, motivo):
    avisos.append({"cpf_cnpj": doc, "campo": campo, "valor_original": valor, "motivo": motivo})


# ---------- limpeza genérica ----------
def texto(v, limite=None):
    if v is None or (isinstance(v, float) and pd.isna(v)) or pd.isna(v):
        return ""
    s = re.sub(r"\s+", " ", str(v)).strip()
    if s.upper() in {"NAN", "NONE", "NULL", "NAT"}:
        return ""
    return s[:limite] if limite else s


def digitos(v):
    return re.sub(r"\D", "", texto(v))


def data_br(v, doc, campo, minimo=dt.date(1900, 1, 2)):
    s = texto(v)
    if not s:
        return ""
    # Excel lido como texto vira "1985-03-07 00:00:00"; CSV costuma vir "07/03/1985"
    iso = re.match(r"^\d{4}-\d{2}-\d{2}", s)
    d = pd.to_datetime(s[:10] if iso else s, dayfirst=not iso, errors="coerce")
    if pd.isna(d) or not (minimo <= d.date() <= dt.date.today()):
        avisar(doc, campo, s, "data inválida ou fora do intervalo; deixada em branco")
        return ""
    return d.strftime("%d/%m/%Y")


def cep(v, doc):
    d = digitos(v)
    if not d:
        return ""
    d = d.zfill(8)
    if len(d) != 8 or d == "00000000":
        avisar(doc, "CEP", v, "CEP inválido; deixado em branco")
        return ""
    return f"{d[:5]}-{d[5:]}"


def telefone(v, prefixo, doc, campo):
    d = digitos(v)
    if not d:
        return ""
    d = d.lstrip("0")
    if len(d) in (12, 13) and d.startswith("55"):
        d = d[2:]
    if len(d) in (8, 9):  # sem DDD: tenta o CLI_PREFIXO
        ddd = digitos(prefixo).lstrip("0")
        if len(ddd) == 2:
            d = ddd + d
    if len(d) not in (10, 11):
        avisar(doc, campo, v, "telefone sem DDD ou com tamanho inválido; deixado em branco")
        return ""
    return f"({d[:2]}) {d[2:-4]}-{d[-4:]}"


EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[A-Za-z]{2,}$")


def email(v, doc):
    s = texto(v).lower().replace(" ", "")
    if not s:
        return ""
    s = re.split(r"[;,]", s)[0]  # se vier mais de um, fica o primeiro
    if not EMAIL_RE.match(s) or len(s) > 50:
        avisar(doc, "E-mail", v, "e-mail inválido ou maior que 50 caracteres; deixado em branco")
        return ""
    return s


def sexo(v):
    s = texto(v).upper()[:1]
    return s if s in ("M", "F") else ""


# "RUA X, 19" / "AV Y, 2510 - BLOCO 2 AP 301" / "RUA Z, S/N"
ENDERECO_RE = re.compile(r"^(?P<rua>.+?)\s*,\s*(?P<num>\d+[A-Z]?|S\.?/?N\.?)\b\s*[-,/]?\s*(?P<compl>.*)$", re.I)


def endereco(v, doc):
    s = texto(v)
    if not s:
        return "", "", ""
    m = ENDERECO_RE.match(s)
    if not m:
        sn = re.match(r"^(?P<rua>.+?)\s*,?\s+S\.?/?N\.?$", s, re.I)  # "RUA X S/N" sem vírgula
        if sn:
            return sn["rua"][:250], "S/N", ""
        avisar(doc, "Número", s, "número não identificado no endereço; preenchido como S/N")
        return s[:250], "S/N", ""
    num = m["num"].upper()
    num = "S/N" if num.startswith("S") else num
    return m["rua"][:250], num[:20], m["compl"].strip(" -,")[:60]


# ---------- município (CLI_MUNICIPIO é código IBGE; CLI_CIDADE vem vazio às vezes) ----------
def sem_acento(s):
    return unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()


def mapa_municipios(df_legado: pd.DataFrame) -> dict:
    # 1) aprende com o próprio arquivo: linhas que têm código e nome
    par = df_legado[["CLI_MUNICIPIO", "CLI_CIDADE"]].map(texto)
    par = par[(par.CLI_MUNICIPIO != "") & (par.CLI_CIDADE != "")]
    mapa = par.groupby("CLI_MUNICIPIO")["CLI_CIDADE"].agg(lambda s: s.mode().iat[0]).to_dict()

    # 2) completa com a lista do IBGE (uma chamada, guardada em ref/)
    if not CACHE_IBGE.exists():
        try:
            url = "https://servicodados.ibge.gov.br/api/v1/localidades/municipios"
            with urllib.request.urlopen(url, timeout=30) as r:
                lista = json.load(r)
            pd.DataFrame({"codigo": [str(m["id"]) for m in lista],
                          "nome": [m["nome"] for m in lista]}).to_csv(CACHE_IBGE, index=False)
        except Exception as e:  # sem internet: segue só com o que aprendeu do arquivo
            print(f"Aviso: não consegui baixar a lista do IBGE ({e}).")
    if CACHE_IBGE.exists():
        ibge = pd.read_csv(CACHE_IBGE, dtype=str)
        for cod, nome in zip(ibge.codigo, ibge.nome):
            mapa.setdefault(cod, sem_acento(nome).upper())
    return mapa


# ---------- montagem ----------
def montar_linha(r, municipios) -> dict:
    doc = texto(r["doc_norm"])
    rua, num, compl = endereco(r["CLI_ENDERECO"], doc)

    cidade = texto(r["CLI_CIDADE"], 40)
    if not cidade:
        cod = digitos(r["CLI_MUNICIPIO"])
        cidade = municipios.get(cod, "")[:40]
        if not cidade:
            avisar(doc, "Cidade", r["CLI_MUNICIPIO"], "cidade vazia e código IBGE não encontrado")

    linha = {
        "CPF/CNPJ": doc,
        "Nome/Razão Social": texto(r["CLI_NOME"], 60).upper(),
        "Tipo": TIPO_MICROVIX,
        "Data de Nascimento": data_br(r["CLI_NASCIMENTO"], doc, "Data de Nascimento"),
        "Sexo": sexo(r["CLI_SEXO"]),
        "Nome da mãe": texto(r["CLI_MAE"], 60).upper(),
        "Nome do pai": texto(r["CLI_PAI"], 60).upper(),
        "CEP": cep(r["CLI_CEP"], doc),
        "Endereço": rua,
        "Número": num,
        "Complemento": compl,
        "Bairro": texto(r["CLI_BAIRRO"], 60),
        "Cidade": cidade,
        "UF": texto(r["CLI_ESTADO"], 2).upper(),
        "País": texto(r["CLI_PAIS"]) or "BRASIL",
        "Data de Cadastro do Cliente": data_br(r["CLI_D_CADASTRO"], doc, "Data de Cadastro"),
        "Telefone": telefone(r["CLI_TELEFONE"], r["CLI_PREFIXO"], doc, "Telefone"),
        "Celular": telefone(r["CLI_CELULAR"], r["CLI_PREFIXO"], doc, "Celular"),
        "E-mail": email(r["CLI_EMAIL"], doc),
        "Identidade/RG": texto(r["CLI_IDENTIDADE"], 20),
        "Observação": texto(r["CLI_OBSERVACAO"], 500),
    }

    faltando = [c for c in ("CEP", "Endereço", "Bairro", "Cidade", "UF") if not linha[c]]
    if faltando:
        avisar(doc, ", ".join(faltando), "", "endereço incompleto: pode ser rejeitado se o Microvix exigir endereço para NF-e")
    return linha


def gravar_no_modelo(linhas: list[dict], destino: Path) -> None:
    wb = openpyxl.load_workbook(MODELO)
    ws = wb.active
    cabecalho = {c.value: c.column for c in ws[1] if c.value}
    desconhecidas = set(linhas[0]) - set(cabecalho) if linhas else set()
    if desconhecidas:
        raise SystemExit(f"Colunas não encontradas no modelo: {desconhecidas}")
    for i, linha in enumerate(linhas, start=2):
        for campo, valor in linha.items():
            if valor:
                cel = ws.cell(row=i, column=cabecalho[campo], value=valor)
                cel.number_format = "@"  # texto: preserva zeros à esquerda do CPF e do CEP
    wb.save(destino)


def main() -> None:
    df = pd.read_csv(ENTRADA, sep=";", dtype=str, encoding="utf-8-sig")
    print(f"{len(df)} clientes a converter")
    municipios = mapa_municipios(df)
    linhas = [montar_linha(r, municipios) for _, r in df.iterrows()]

    SAIDA.mkdir(parents=True, exist_ok=True)
    gravar_no_modelo(linhas[:QTD_TESTE], SAIDA / f"clientes_TESTE_{QTD_TESTE}.xlsx")
    gravar_no_modelo(linhas[QTD_TESTE:], SAIDA / "clientes_importacao.xlsx")

    av = pd.DataFrame(avisos, columns=["cpf_cnpj", "campo", "valor_original", "motivo"])
    av.to_csv(SAIDA / "avisos.csv", index=False, sep=";", encoding="utf-8-sig")

    print(f"Teste:     {QTD_TESTE} clientes  -> {SAIDA / f'clientes_TESTE_{QTD_TESTE}.xlsx'}")
    print(f"Restante:  {len(linhas) - QTD_TESTE} clientes -> {SAIDA / 'clientes_importacao.xlsx'}")
    print(f"Avisos:    {len(av)} -> {SAIDA / 'avisos.csv'}")
    if not av.empty:
        print(av.groupby("motivo").size().sort_values(ascending=False).to_string())


if __name__ == "__main__":
    main()
