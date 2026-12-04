"""Testes do comparativo diário (dados sintéticos). Rodar: python -m unittest tests.test_comparativo_diario -v"""
import datetime as dt
import sys
import tempfile
import unittest
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from comparativo_diario import ler_legado, ler_pasta_legado, montar_tabela  # noqa: E402

D = dt.date


def dias(lista):
    return pd.DataFrame(lista, columns=["data", "pecas", "valor"])


class TestMontarTabela(unittest.TestCase):
    def setUp(self):
        self.atual = dias([(D(2026, 12, 1), 10, 1000.0), (D(2026, 12, 3), 5, 500.0)])
        self.ant = dias([(D(2025, 12, 1), 8, 800.0), (D(2025, 12, 2), 2, 200.0),
                         (D(2025, 12, 3), 5, 1000.0), (D(2025, 12, 31), 1, 100.0)])
        self.df = montar_tabela(self.atual, self.ant, 2026, 12, D(2026, 12, 3)).set_index("data")

    def test_um_dia_por_dia_do_mes(self):
        self.assertEqual(len(self.df), 31)

    def test_dia_sem_venda_e_zero_e_acumulado_se_mantem(self):
        r = self.df.loc[D(2026, 12, 2)]
        self.assertEqual(r.valor, 0)
        self.assertEqual(r.valor_acum, 1000)

    def test_acumulado_e_variacao_do_periodo(self):
        r = self.df.loc[D(2026, 12, 3)]
        self.assertEqual((r.valor_acum, r.pecas_acum), (1500, 15))
        self.assertEqual((r.valor_acum_ant, r.pecas_acum_ant), (2000, 15))
        self.assertAlmostEqual(r.var_valor_acum, -0.25)
        self.assertAlmostEqual(r.var_pecas_acum, 0.0)
        self.assertAlmostEqual(r.var_valor, -0.5)

    def test_futuro_vazio_e_ano_anterior_ate_o_fim(self):
        r = self.df.loc[D(2026, 12, 31)]
        self.assertTrue(pd.isna(r.valor_acum))
        self.assertTrue(pd.isna(r.var_valor_acum))
        self.assertEqual(r.valor_acum_ant, 2100)

    def test_variacao_vazia_quando_ano_anterior_zero(self):
        atual = dias([(D(2026, 12, 2), 1, 50.0)])
        df = montar_tabela(atual, self.ant.iloc[[0]], 2026, 12, D(2026, 12, 2)).set_index("data")
        self.assertTrue(pd.isna(df.loc[D(2026, 12, 2), "var_valor"]))

    def test_sem_ano_anterior(self):
        df = montar_tabela(self.atual, None, 2026, 12, D(2026, 12, 3))
        self.assertTrue(df["valor_acum_ant"].isna().all())
        self.assertEqual(df["valor_acum"].max(), 1500)

    def test_29_de_fevereiro_sem_par(self):
        df = montar_tabela(dias([(D(2028, 2, 29), 1, 10.0)]), dias([]), 2028, 2, D(2028, 2, 29))
        self.assertIsNone(df.iloc[-1]["data_ant"])


class TestLerLegado(unittest.TestCase):
    def test_csv_brasileiro_somado_por_dia(self):
        with tempfile.TemporaryDirectory() as tmp:
            arq = Path(tmp) / "v.csv"
            arq.write_text("Data;Loja;Peças;Valor\n01/12/2025;A;3;1.234,50\n01/12/2025;B;2;100,00\n"
                           "02/12/2025;A;1;10,00\n", encoding="utf-8")
            df = ler_legado(arq).set_index("data")
        self.assertEqual(df.loc[D(2025, 12, 1), "pecas"], 5)
        self.assertAlmostEqual(df.loc[D(2025, 12, 1), "valor"], 1334.5)

    def test_coluna_faltando(self):
        with tempfile.TemporaryDirectory() as tmp:
            arq = Path(tmp) / "v.csv"
            arq.write_text("data;valor\n01/12/2025;10,00\n", encoding="utf-8")
            with self.assertRaises(ValueError):
                ler_legado(arq)

    def test_excel_com_titulo_acima_e_linha_de_total(self):
        with tempfile.TemporaryDirectory() as tmp:
            arq = Path(tmp) / "v.xlsx"
            pd.DataFrame([["Relatório de vendas", None, None], [None, None, None],
                          ["Data Emissão", "Qtde Vendida", "Valor Líquido"],
                          [dt.datetime(2025, 12, 1), 3, 300.0], [dt.datetime(2025, 12, 2), 1, 50.5],
                          ["Total", 4, 350.5]]).to_excel(arq, header=False, index=False)
            df = ler_legado(arq)
        self.assertEqual(len(df), 2)
        self.assertAlmostEqual(df["valor"].sum(), 350.5)

    def test_csv_windows_1252(self):
        with tempfile.TemporaryDirectory() as tmp:
            arq = Path(tmp) / "v.csv"
            arq.write_bytes("Data;Peças;Valor\n01/12/2025;2;20,00\n".encode("cp1252"))
            self.assertEqual(ler_legado(arq)["pecas"].sum(), 2)


class TestPastaImport(unittest.TestCase):
    def test_soma_arquivos_filtra_mes_e_pula_outros(self):
        with tempfile.TemporaryDirectory() as tmp:
            pasta = Path(tmp)
            (pasta / "bangu.csv").write_text("data;qtd;total\n01/12/2025;2;20,00\n01/11/2025;9;90,00\n")
            (pasta / "sub").mkdir()
            (pasta / "sub" / "ilha.csv").write_text("data;qtd;total\n01/12/2025;3;30,00\n")
            (pasta / "clientes.csv").write_text("nome;cpf\nFulana;123\n")
            df, avisos, usados = ler_pasta_legado(pasta, D(2025, 12, 1), D(2025, 12, 31))
        self.assertEqual(len(usados), 2)
        self.assertEqual(df["pecas"].tolist(), [5])
        self.assertAlmostEqual(df["valor"].sum(), 50.0)
        self.assertTrue(any("clientes.csv" in a for a in avisos))
        self.assertTrue(any("mais de um arquivo" in a for a in avisos))

    def test_pasta_inexistente(self):
        df, avisos, usados = ler_pasta_legado(Path("/nao/existe"), D(2025, 12, 1), D(2025, 12, 31))
        self.assertIsNone(df)
        self.assertEqual(usados, [])


if __name__ == "__main__":
    unittest.main()
