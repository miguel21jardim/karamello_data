"""Testes do comparativo diário (dados sintéticos). Rodar: python -m unittest tests.test_comparativo_diario -v"""
import datetime as dt
import sys
import tempfile
import unittest
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from comparativo_diario import ler_alterdata, montar_tabela, vendas_alterdata  # noqa: E402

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


COLS = ["VEN_CODIGO", "VEN_PRODUTO", "VEN_VALOR", "VEN_QUANTIDADE", "VEN_NATUREZA", "VEN_PRECO_TABELA",
        "VEN_FILIAL", "VEN_LIQUIDO", "VEN_DATA"]


def extracao(pasta: Path, linhas, nome="extracao_vendas.xlsx") -> Path:
    """Grava um xlsx no layout do Alterdata. linhas: (data, filial, natureza, qtd, liquido, preco_tabela)."""
    arq = pasta / nome
    pd.DataFrame([{"VEN_CODIGO": "000001", "VEN_PRODUTO": "0100", "VEN_VALOR": liq, "VEN_QUANTIDADE": q,
                   "VEN_NATUREZA": nat, "VEN_PRECO_TABELA": tab, "VEN_FILIAL": fil, "VEN_LIQUIDO": liq,
                   "VEN_DATA": dt.datetime.combine(d, dt.time())}
                  for d, fil, nat, q, liq, tab in linhas], columns=COLS).to_excel(arq, index=False)
    return arq


class TestAlterdata(unittest.TestCase):
    LINHAS = [
        (D(2025, 12, 1), "15", "41", 2, 300.0, 199.9),       # venda
        (D(2025, 12, 1), "06", "41", 1, 100.0, 99.9),        # venda
        (D(2025, 12, 1), "15", "21", 1, 120.0, 129.9),       # devolução: subtrai
        (D(2025, 12, 1), "05", "41", 4, 400.0, 99.9),        # Atacado: fora
        (D(2025, 12, 2), "22", "41", 1, 58000.0, 259.9),     # acerto: fora
        (D(2025, 12, 2), "23", "41", 1, 80.0, 89.9),
        (D(2025, 12, 3), "10", "99", 1, 50.0, 49.9),         # natureza desconhecida: fora com aviso
        (D(2025, 11, 30), "15", "41", 9, 900.0, 99.9),       # fora do mês
    ]

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.pasta = Path(self.tmp.name)
        self.arq = extracao(self.pasta, self.LINHAS)
        self.dia, self.avisos, self.descarte = vendas_alterdata(ler_alterdata(self.arq), D(2025, 12, 1),
                                                                D(2025, 12, 31))
        self.dia = self.dia.set_index("data")

    def tearDown(self):
        self.tmp.cleanup()

    def test_venda_menos_devolucao_sem_atacado(self):
        self.assertEqual(self.dia.loc[D(2025, 12, 1), "pecas"], 2)
        self.assertAlmostEqual(self.dia.loc[D(2025, 12, 1), "valor"], 280.0)
        self.assertEqual(self.descarte["filiais"], {"Atacado": (1, 400.0)})

    def test_acerto_descartado_com_aviso(self):
        self.assertAlmostEqual(self.dia.loc[D(2025, 12, 2), "valor"], 80.0)
        self.assertEqual(self.descarte["acertos"], (1, 58000.0))
        self.assertTrue(any("acerto" in a and "02/12/2025" in a for a in self.avisos))

    def test_natureza_desconhecida_e_fora_do_mes(self):
        self.assertNotIn(D(2025, 12, 3), self.dia.index)
        self.assertNotIn(D(2025, 11, 30), self.dia.index)
        self.assertTrue(any("natureza desconhecida" in a for a in self.avisos))

    def test_coluna_faltando(self):
        arq = self.pasta / "outro.xlsx"
        pd.DataFrame({"VEN_DATA": [dt.datetime(2025, 12, 1)], "VEN_LIQUIDO": [1.0]}).to_excel(arq, index=False)
        with self.assertRaises(ValueError):
            ler_alterdata(arq)

    def test_cache_parquet(self):
        cache = self.pasta / "cache.parquet"
        primeira = ler_alterdata(self.arq, cache)
        self.assertTrue(cache.exists())
        self.arq.unlink()
        extracao(self.pasta, self.LINHAS[:1])           # xlsx mais novo que o cache: relê
        nova = ler_alterdata(self.arq, cache)
        self.assertEqual((len(primeira), len(nova)), (len(self.LINHAS), 1))
        self.assertEqual(len(ler_alterdata(self.arq, cache)), 1)   # agora vem do cache


if __name__ == "__main__":
    unittest.main()
