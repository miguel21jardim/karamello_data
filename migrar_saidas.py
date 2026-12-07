"""Migração única: move as saídas do layout antigo para uma pasta por relatório em data/gold.

Layout antigo -> novo:
    saidas/relatorio_karamello_*.xlsx            -> data/gold/relatorio_karamello/
    saidas/comparativo_diario_*.xlsx/.pdf        -> data/gold/comparativo_diario/
    data/gold/01_ranking_produtos.xlsx           -> data/gold/ranking_produtos/
    data/gold/02_cobertura.xlsx                  -> data/gold/cobertura/
    data/gold/03_vendas_tamanho_linha.xlsx       -> data/gold/vendas_tamanho_linha/
    data/gold/04_ameacas_ruptura.xlsx            -> data/gold/ameacas_ruptura/
    data/gold/05_valor_medio.xlsx                -> data/gold/valor_medio/
    data/gold/pdf/ranking_produtos_*.pdf         -> data/gold/ranking_produtos/
    data/gold/pdf/cobertura_estoque_*.pdf        -> data/gold/cobertura/
    data/gold/validacao_saldo_estoque.xlsx       -> data/gold/validacao_estoque/       (parquet -> parquet/)
    data/gold/ciclo_vida_*.xlsx, dicionario_*    -> data/gold/ciclo_vida/              (parquet -> parquet/)
    data/gold/evolucao_estoque_semanal*.xlsx     -> data/gold/evolucao_estoque/        (parquet -> parquet/)
    data/gold/transferencias/                    (já está no lugar)

Uso:
    python migrar_saidas.py              # só mostra o que faria
    python migrar_saidas.py --executar   # move e apaga as pastas antigas que ficarem vazias

Se o destino já existe, o arquivo antigo não é movido (avisa). Rodar de novo não faz nada.
"""
import argparse
import fnmatch
import shutil
import sys
from pathlib import Path

from caminhos import GOLD, RAIZ, relativo

SAIDAS_ANTIGA = RAIZ / "saidas"

# (pasta antiga, padrão do nome, pasta nova)
REGRAS = [
    (SAIDAS_ANTIGA, "relatorio_karamello_*", GOLD / "relatorio_karamello"),
    (SAIDAS_ANTIGA, "comparativo_diario_*", GOLD / "comparativo_diario"),
    (GOLD, "01_ranking_produtos.xlsx", GOLD / "ranking_produtos"),
    (GOLD, "02_cobertura.xlsx", GOLD / "cobertura"),
    (GOLD, "03_vendas_tamanho_linha.xlsx", GOLD / "vendas_tamanho_linha"),
    (GOLD, "04_ameacas_ruptura.xlsx", GOLD / "ameacas_ruptura"),
    (GOLD, "05_valor_medio.xlsx", GOLD / "valor_medio"),
    (GOLD / "pdf", "ranking_produtos_*.pdf", GOLD / "ranking_produtos"),
    (GOLD / "pdf", "cobertura_estoque_*.pdf", GOLD / "cobertura"),
    (GOLD, "validacao_saldo_estoque.xlsx", GOLD / "validacao_estoque"),
    (GOLD / "parquet", "validacao_saldo_estoque.parquet", GOLD / "validacao_estoque" / "parquet"),
    (GOLD, "ciclo_vida_*.xlsx", GOLD / "ciclo_vida"),
    (GOLD, "dicionario_ciclo_vida.xlsx", GOLD / "ciclo_vida"),
    (GOLD / "parquet", "ciclo_vida_*.parquet", GOLD / "ciclo_vida" / "parquet"),
    (GOLD, "evolucao_estoque_semanal*.xlsx", GOLD / "evolucao_estoque"),
    (GOLD / "parquet", "evolucao_estoque_semanal*.parquet", GOLD / "evolucao_estoque" / "parquet"),
]
PASTAS_ANTIGAS = [GOLD / "pdf", GOLD / "parquet", SAIDAS_ANTIGA]


def planejar() -> tuple[list[tuple[Path, Path]], list[str]]:
    """Lista de (origem, destino) e avisos (destino já existe)."""
    movimentos, avisos = [], []
    for pasta, padrao, destino in REGRAS:
        if not pasta.is_dir():
            continue
        for arq in sorted(pasta.iterdir()):
            if not arq.is_file() or not fnmatch.fnmatch(arq.name, padrao):
                continue
            alvo = destino / arq.name
            if alvo.exists():
                avisos.append(f"{relativo(arq)}: já existe {relativo(alvo)}; ficou onde estava")
            else:
                movimentos.append((arq, alvo))
    return movimentos, avisos


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--executar", action="store_true", help="move de verdade (sem isso, só mostra)")
    args = ap.parse_args(argv)

    movimentos, avisos = planejar()
    for a in avisos:
        print(f"AVISO: {a}")
    if not movimentos:
        print("Nada a mover: as saídas já estão no layout novo.")
    for origem, destino in movimentos:
        print(f"{'mover' if args.executar else 'moveria'}: {relativo(origem)} -> {relativo(destino)}")
        if args.executar:
            destino.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(origem), str(destino))
    if not args.executar:
        if movimentos:
            print(f"\n{len(movimentos)} arquivo(s). Para mover: python migrar_saidas.py --executar")
        return 0
    for pasta in PASTAS_ANTIGAS:
        if pasta.is_dir() and not any(pasta.iterdir()):
            pasta.rmdir()
            print(f"pasta vazia removida: {relativo(pasta)}")
        elif pasta.is_dir():
            print(f"AVISO: {relativo(pasta)} não ficou vazia; confira o que sobrou lá")
    print(f"{len(movimentos)} arquivo(s) movido(s).")
    return 0


if __name__ == "__main__":
    sys.exit(main())
