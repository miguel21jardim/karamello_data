"""Recria o adhoc/analise.duckdb do zero a partir do setup_views.sql.

Idempotente: apaga o banco, cria as views e confere se todas abrem, listando as linhas de cada uma.
Rodar da raiz do repositório (ou de qualquer lugar):
    python adhoc/setup.py
"""
import sys
from pathlib import Path

import duckdb

ADHOC = Path(__file__).resolve().parent
RAIZ = ADHOC.parent
BANCO = ADHOC / "analise.duckdb"
SQL = ADHOC / "setup_views.sql"


def recriar():
    for arq in [BANCO, BANCO.with_name(BANCO.name + ".wal")]:
        arq.unlink(missing_ok=True)

    con = duckdb.connect(str(BANCO))
    # as views usam caminhos relativos à raiz do repositório
    con.execute(f"set file_search_path = '{RAIZ.as_posix()}'")
    con.execute(SQL.read_text(encoding="utf-8"))

    views = [r[0] for r in con.execute(
        "select view_name from duckdb_views() where not internal order by view_name").fetchall()]
    erros = 0
    print(f"{BANCO.relative_to(RAIZ)}: {len(views)} views")
    for v in views:
        try:
            n = con.execute(f'select count(*) from "{v}"').fetchone()[0]
            print(f"  {v:<28} {n:>8,} linhas".replace(",", "."))
        except duckdb.Error as e:
            erros += 1
            print(f"  {v:<28} ERRO: {e}")
    con.close()
    return erros


if __name__ == "__main__":
    sys.exit(1 if recriar() else 0)
