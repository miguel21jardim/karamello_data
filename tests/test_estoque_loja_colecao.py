"""Testes do relatório de estoque por loja x coleção, com dados sintéticos.

Rodar da raiz do repositório:
    python -m unittest tests.test_estoque_loja_colecao -v
"""
import sys
import tempfile
import unittest
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import datetime as dt  # noqa: E402

import estoque_loja_colecao as E  # noqa: E402
import pdf_relatorios as P  # noqa: E402

LOJAS = pd.DataFrame({"cnpj": ["A", "B", "C"], "codigo_loja": [2, 1, 3],
                      "loja": ["2 - Bangu", "1 - Matriz", "3 - Méier"]})
PROD = pd.DataFrame({"cod_produto": [1, 2, 3, 4, 5],
                     "colecao": ["VERAO 26", "VERAO 26", "BORDO", "ANTIGA", None],
                     "id_colecao": [9, 9, 5, 1, None]})


def estoque(linhas):
    """linhas: (cnpj, cod_produto, estoque, preco_venda, custo_medio)."""
    return pd.DataFrame(linhas, columns=["cnpj", "cod_produto", "estoque", "preco_venda", "custo_medio"])


EST = estoque([
    ("A", 1, 10, 100.0, 40.0),
    ("A", 2, 5, 200.0, 80.0),
    ("A", 3, 2, 50.0, 20.0),
    ("B", 1, -3, 100.0, 40.0),    # negativo: conta zero
    ("B", 5, 4, 30.0, None),       # sem coleção, sem custo
    ("C", 3, 1, None, 10.0),       # sem preço
    ("A", 4, 0, 10.0, 5.0),        # coleção ANTIGA zerada na rede
])


class TestMontar(unittest.TestCase):
    def setUp(self):
        self.r = E.montar(EST, PROD, LOJAS)
        self.b = self.r["base"]

    def test_produto_cartesiano(self):
        self.assertEqual(self.r["colecoes"], ["VERAO 26", "BORDO", "ANTIGA", E.SEM_COLECAO])
        self.assertEqual(len(self.b), 3 * 4)
        self.assertEqual(set(map(tuple, self.b[["loja", "colecao"]].values)),
                         {(l, c) for l in LOJAS["loja"] for c in self.r["colecoes"]})

    def test_zerada_aparece_zerada(self):
        linha = self.b[(self.b["loja"] == "3 - Méier") & (self.b["colecao"] == "VERAO 26")].iloc[0]
        self.assertEqual((linha["pecas"], linha["valor"]), (0, 0))

    def test_valores(self):
        g = self.b.set_index(["loja", "colecao"])
        self.assertEqual(g.loc[("2 - Bangu", "VERAO 26"), "pecas"], 15)
        self.assertEqual(g.loc[("2 - Bangu", "VERAO 26"), "valor"], 10 * 100 + 5 * 200)
        self.assertEqual(g.loc[("2 - Bangu", "VERAO 26"), "valor_custo"], 10 * 40 + 5 * 80)
        self.assertEqual(g.loc[("1 - Matriz", "VERAO 26"), "pecas"], 0)          # negativo vira zero
        self.assertEqual(g.loc[("3 - Méier", "BORDO"), "valor"], 0)              # sem preço
        self.assertAlmostEqual(g.loc[("2 - Bangu", "BORDO"), "pct_pecas_loja"], 2 / 17)

    def test_ordem_e_zeradas(self):
        self.assertEqual(list(self.b["loja"].drop_duplicates()), ["1 - Matriz", "2 - Bangu", "3 - Méier"])
        self.assertEqual(self.r["zeradas"], ["ANTIGA"])
        g = self.b[self.b["colecao"] == "ANTIGA"]
        self.assertEqual((len(g), g["pecas"].sum()), (3, 0))   # zerada na rede, mas aparece em toda loja

    def test_sem_colecao_so_com_estoque(self):
        r = E.montar(EST[EST["cod_produto"] != 5], PROD, LOJAS)
        self.assertNotIn(E.SEM_COLECAO, r["colecoes"])

    def test_conferencias(self):
        c = self.r["conferencia"]
        self.assertEqual(c["pecas_total"], 22)
        self.assertEqual(self.b["pecas"].sum(), 22)
        self.assertEqual(c["saldos_negativos"], 1)
        self.assertEqual(c["pecas_sem_preco"], 1)
        self.assertEqual(c["pecas_sem_custo"], 4)
        self.assertEqual(c["pecas_sem_colecao"], 4)

    def test_loja_fora_do_cadastro_nao_some(self):
        r = E.montar(pd.concat([EST, estoque([("Z", 1, 7, 100.0, 40.0)])]), PROD, LOJAS)
        self.assertEqual(r["conferencia"]["cnpjs_fora_do_cadastro"], ["Z"])
        self.assertEqual(r["base"]["pecas"].sum(), 29)

    def test_por_loja_e_matriz(self):
        pl = E.por_loja(self.b)
        tot = pl[pl["colecao"] == E.TOTAL_LOJA].set_index("loja")
        self.assertEqual(tot.loc["2 - Bangu", "pecas"], 17)
        self.assertEqual(tot.loc["2 - Bangu", "valor"], 2100)
        self.assertEqual(pl.iloc[-1]["loja"], E.TOTAL_REDE)
        self.assertEqual(pl.iloc[-1]["pecas"], 22)
        m = E.matriz(self.b, self.r["colecoes"], "pecas")
        self.assertEqual(list(m.columns), ["Loja", "VERAO 26", "BORDO", "ANTIGA", E.SEM_COLECAO, "Total"])
        self.assertEqual(m.iloc[-1]["Total"], 22)
        self.assertEqual(m.set_index("Loja").loc["2 - Bangu", "Total"], 17)

    def test_gravar(self):
        with tempfile.TemporaryDirectory() as d:
            arq = Path(d) / "x.xlsx"
            E.gravar(arq, self.r, "nota", E.textos_notas(self.r, "nota"))
            wb = load_workbook(arq)
            self.assertEqual(wb.sheetnames, ["Por loja", "Peças", "Valor", "Base", "NOTAS"])
            self.assertEqual(wb["Base"].max_row, 3 + 12)
            self.assertIn("preço de venda", " ".join(str(c.value) for c in wb["NOTAS"]["A"]))


    def test_pdf_so_aba_por_loja(self):
        cfg = P.carregar_config(P.CONFIG_PDF)
        self.assertIn("estoque_colecao", P.relatorios_a_gerar(cfg))
        r = cfg["relatorios"]["estoque_colecao"]
        self.assertEqual(r["arquivo"], f"{E.PASTA}/{E.ARQUIVO}")
        with tempfile.TemporaryDirectory() as d:
            arq, copia = Path(d) / "x.xlsx", Path(d) / "copia.xlsx"
            E.gravar(arq, self.r, "nota", E.textos_notas(self.r, "nota"))
            avisos = []
            linhas = P.preparar_copia(arq, copia, r, dt.datetime(2026, 12, 14), avisos)
            self.assertEqual(linhas, len(E.por_loja(self.b)))
            self.assertEqual(avisos, [])                       # toda coluna tem largura configurada
            self.assertEqual(load_workbook(copia).sheetnames, ["Por loja"])


if __name__ == "__main__":
    unittest.main()
