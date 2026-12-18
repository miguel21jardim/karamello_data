"""Testes do relatório de performance de vendedoras (dados sintéticos).
Rodar: python -m unittest tests.test_performance_vendedoras -v"""
import datetime as dt
import sys
import tempfile
import unittest
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from openpyxl import load_workbook  # noqa: E402

import performance_vendedoras as PV  # noqa: E402

D = dt.date
LOJAS = pd.DataFrame({"cnpj": ["M", "A", "B"], "codigo_loja": [1, 2, 3],
                      "loja": ["1 - Matriz", "2 - Bangu", "3 - Caxias"]})
CAD = pd.DataFrame({"cod_vendedor": [10, 20, 30, 99], "nome_vendedor": ["Ana", "Bia", "Cris", "SISTEMA"],
                    "ativo": [True, True, False, True], "data_saida": [pd.NaT, pd.NaT, D(2026, 11, 30), pd.NaT]})


def item(cnpj, doc, data, vend, tipo, qtd, valor, tabela):
    sinal = -1 if tipo in ("Devolução", "Troca") else 1
    return dict(cnpj=cnpj, documento_id=doc, data=data, cod_vendedor=vend, tipo_movimento=tipo,
                quantidade=sinal * qtd, valor_liquido=sinal * valor, preco_tabela=tabela)


VENDAS = pd.DataFrame([
    # novembro: Ana vende 300 na Bangu
    item("A", "n1", D(2026, 11, 5), 10, "Venda", 3, 300.0, 100.0),
    # dezembro: Ana vende 2 cupons na Bangu (1 com 2 peças) e 1 na Caxias, e lança uma devolução
    item("A", "d1", D(2026, 12, 2), 10, "Venda", 2, 180.0, 100.0),
    item("A", "d2", D(2026, 12, 3), 10, "Venda", 1, 100.0, 100.0),
    item("A", "d3", D(2026, 12, 4), 10, "Devolução", 1, 80.0, 100.0),
    item("B", "d4", D(2026, 12, 5), 10, "Venda", 1, 200.0, 200.0),
    # Bia na Bangu, com troca lançada
    item("A", "d5", D(2026, 12, 6), 20, "Venda", 5, 500.0, 100.0),
    item("A", "d6", D(2026, 12, 6), 20, "Troca", 1, 50.0, 100.0),
    # sem vendedora e e-commerce
    item("A", "d7", D(2026, 12, 7), 0, "Venda", 1, 50.0, 50.0),
    item("M", "d8", D(2026, 12, 8), 30, "Venda", 1, 1000.0, 1000.0),
    # usuário genérico do Microvix numa loja física
    item("B", "d9", D(2026, 12, 9), 99, "Venda", 1, 900.0, 900.0),
])


class TestCalculo(unittest.TestCase):
    def setUp(self):
        self.v = PV.preparar(VENDAS, LOJAS, CAD)
        self.det = PV.detalhe_vendedora_loja_mes(self.v).set_index(["mes", "loja", "vendedora"])
        self.rank = PV.ranking(self.v, "2026-12").set_index("vendedora")

    def test_metricas_da_vendedora_na_loja(self):
        r = self.det.loc[("2026-12", "2 - Bangu", "Ana")]
        self.assertAlmostEqual(r.faturamento, 200.0)          # 180 + 100 − 80
        self.assertEqual(r.cupons, 2)                          # devolução não é cupom
        self.assertAlmostEqual(r.ticket, 100.0)
        self.assertAlmostEqual(r.pecas, 2)
        self.assertAlmostEqual(r.desconto, 1 - 280 / 300)      # só itens de venda
        self.assertAlmostEqual(r.pct_dev_trocas, 80 / 280)
        self.assertAlmostEqual(r.variacao, 200 / 300 - 1)

    def test_participacao_na_loja_inclui_sem_vendedora(self):
        r = self.det.loc[("2026-12", "2 - Bangu", "Bia")]
        self.assertAlmostEqual(r.faturamento, 450.0)
        self.assertAlmostEqual(r.participacao, 450 / 700)     # 200 + 450 + 50
        self.assertEqual(r.posicao_loja, 1)
        self.assertTrue(pd.isna(self.det.loc[("2026-12", "2 - Bangu", "Sem vendedora")].posicao_loja))

    def test_ranking_soma_lojas_e_tira_ecommerce_e_sem_vendedora(self):
        self.assertEqual(list(self.rank.index), ["Bia", "Ana"])
        ana = self.rank.loc["Ana"]
        self.assertAlmostEqual(ana.faturamento, 400.0)         # 200 Bangu + 200 Caxias
        self.assertEqual(ana.lojas, "2 - Bangu, 3 - Caxias")
        self.assertEqual(ana.cupons, 3)
        self.assertAlmostEqual(ana.participacao, 400 / 850)   # Sistema fora do total do ranking
        self.assertAlmostEqual(ana.variacao, 400 / 300 - 1)
        self.assertTrue(pd.isna(self.rank.loc["Bia"].variacao))

    def test_sistema_fica_no_detalhe_e_fora_do_ranking(self):
        self.assertNotIn("SISTEMA", self.rank.index)
        self.assertAlmostEqual(self.det.loc[("2026-12", "3 - Caxias", "SISTEMA")].faturamento, 900.0)

    def test_ecommerce_fica_no_detalhe(self):
        r = self.det.loc[("2026-12", "1 - Matriz", "Cris")]
        self.assertEqual((r.canal, r.situacao), ("E-commerce", "Inativa/desligada"))

    def test_sem_cadastro_mostra_codigo(self):
        v = PV.preparar(VENDAS, LOJAS, None)
        self.assertIn("Código 10", set(v["vendedora"]))
        self.assertEqual(set(v.loc[v["vendedora"] == "Código 10", "situacao"]), {"Sem cadastro"})

    def test_resumo_lojas(self):
        r = PV.resumo_lojas(self.v).set_index(["mes", "loja"]).loc[("2026-12", "2 - Bangu")]
        self.assertAlmostEqual(r.faturamento, 700.0)
        self.assertAlmostEqual(r.sem_vendedora, 50.0)
        self.assertEqual(r.vendedoras, 2)

    def test_mes_parcial(self):
        self.assertEqual(PV.mes_parcial(D(2026, 12, 13)), "2026-12")
        self.assertIsNone(PV.mes_parcial(D(2026, 11, 30)))

    def test_excel_tem_as_abas(self):
        with tempfile.TemporaryDirectory() as tmp:
            arq = Path(tmp) / "x.xlsx"
            notas = PV.notas("2026-12", "2026-12", D(2026, 12, 8), self.v, True)
            PV.gravar(arq, PV.ranking(self.v, "2026-12"), PV.detalhe_vendedora_loja_mes(self.v),
                      PV.resumo_lojas(self.v), notas, "2026-12")
            wb = load_workbook(arq)
            self.assertEqual(wb.sheetnames, ["Ranking", "Vendedora x loja x mês", "Lojas x mês", "NOTAS"])
            self.assertEqual(wb["Ranking"]["C2"].value, "Bia")


if __name__ == "__main__":
    unittest.main()
