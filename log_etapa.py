"""Convenções de saída no console das etapas do pipeline.

Cada script escreve só o que importa para acompanhar o pipeline (linhas gravadas, arquivos gerados,
avisos e erros). Tabelas de diagnóstico e conferências analíticas ficam atrás de --detalhe (ou da variável
de ambiente KARAMELLO_DETALHE=1, que o run_pipeline.py repassa às etapas).

Prefixos que o run_pipeline.py reconhece:
    AVISO:   algo a conferir, mas a etapa seguiu normalmente
    ALERTA:  a etapa terminou, mas com ressalva (código de saída 3); vai para o resumo do pipeline
    ERRO:    falha
"""
import os

CODIGO_ALERTA = 3
_detalhe = os.environ.get("KARAMELLO_DETALHE") == "1"


def ativar_detalhe(ligar: bool = True) -> None:
    global _detalhe
    _detalhe = _detalhe or bool(ligar)


def com_detalhe() -> bool:
    return _detalhe


def detalhe(*partes, **kw) -> None:
    """print só com --detalhe."""
    if _detalhe:
        print(*partes, **kw)


def titulo(texto: str) -> None:
    """Título de seção de diagnóstico (só com --detalhe)."""
    detalhe(f"\n== {texto} ==")


def aviso(msg: str) -> None:
    print(f"AVISO: {msg}")


def alerta(msg: str) -> None:
    print(f"ALERTA: {msg}")


def erro(msg: str) -> None:
    print(f"ERRO: {msg}")
