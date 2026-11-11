"""Cliente mínimo da WebApi Linx Microvix (Web Service de Saída Padrão)."""
import time
import xml.etree.ElementTree as ET

import pandas as pd
import requests


class MicrovixError(Exception):
    """Erro de negócio retornado pela API (ResponseSuccess = False)."""


def montar_xml(metodo: str, parametros: dict) -> bytes:
    root = ET.Element("LinxMicrovix")
    # Na Saída Padrão o usuário/senha são fixos; quem identifica o cliente é a 'chave'.
    ET.SubElement(root, "Authentication", user="linx_export", password="linx_export")
    ET.SubElement(root, "ResponseFormat").text = "xml"
    cmd = ET.SubElement(root, "Command")
    ET.SubElement(cmd, "Name").text = metodo
    params = ET.SubElement(cmd, "Parameters")
    for nome, valor in parametros.items():
        if valor is None:
            continue
        ET.SubElement(params, "Parameter", id=nome).text = str(valor)
    return b'<?xml version="1.0" encoding="utf-8"?>' + ET.tostring(root, encoding="utf-8")


def parse_resposta(conteudo: bytes) -> pd.DataFrame:
    """Converte o retorno C/R/D em DataFrame. Tudo vem como texto; tipagem fica na transformação."""
    try:
        root = ET.fromstring(conteudo)
    except ET.ParseError as e:
        raise MicrovixError(f"Resposta não é XML válido: {conteudo[:300]!r}") from e

    sucesso = (root.findtext("ResponseResult/ResponseSuccess") or "").strip().lower() == "true"
    if not sucesso:
        raise MicrovixError(root.findtext("ResponseResult/Message") or "Erro sem mensagem")

    dados = root.find("ResponseData")
    cabecalho = dados.find("C") if dados is not None else None
    if cabecalho is None:
        return pd.DataFrame()

    colunas = [d.text for d in cabecalho.findall("D")]
    linhas = [[d.text for d in r.findall("D")] for r in dados.findall("R")]
    return pd.DataFrame(linhas, columns=colunas, dtype="string")


class MicrovixClient:
    def __init__(self, chave: str, url: str, timeout: int = 300, tentativas: int = 3):
        self.chave = chave
        self.url = url
        self.timeout = timeout
        self.tentativas = tentativas
        self.session = requests.Session()

    def chamar(self, metodo: str, **parametros) -> pd.DataFrame:
        corpo = montar_xml(metodo, {"chave": self.chave, **parametros})
        for tentativa in range(1, self.tentativas + 1):
            try:
                r = self.session.post(
                    self.url,
                    data=corpo,
                    headers={"Content-Type": "application/xml; charset=utf-8"},
                    timeout=self.timeout,
                )
                r.raise_for_status()
                return parse_resposta(r.content)
            except (requests.ConnectionError, requests.Timeout, requests.HTTPError):
                # Erros de rede são re-tentados; MicrovixError (erro de negócio) sobe direto.
                if tentativa == self.tentativas:
                    raise
                time.sleep(10 * tentativa)
