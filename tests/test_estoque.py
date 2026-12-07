"""Testes das regras de sinal, do saldo diário e das métricas, com dados sintéticos.

Rodar da raiz do repositório:
    python -m unittest discover -s tests -v
"""
import sys
import unittest
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from estoque import ciclo_vida as CV  # noqa: E402
from estoque import validacao as V  # noqa: E402
from estoque.movimento import construir_movimento  # noqa: E402
from estoque.saldo import saldo_diario  # noqa: E402

A, B = "11111111000111", "22222222000122"   # loja A (código de cliente 6), loja B (código 10)
SKU = 1001
_seq = iter(range(1, 10_000))


def linha(cnpj, data, op, qtd, tipo="", nat="", cancelado="N", excluido="N", obs="", doc="1", cliente="",
          data_lancamento=None, sku=SKU, cod_nat=""):
    return {
        "cnpj": cnpj, "transacao": next(_seq), "identificador": f"id{doc}", "documento": doc, "serie": "D1",
        "codigo_cliente": cliente, "data_documento": pd.Timestamp(data),
        "data_lancamento": pd.Timestamp(data_lancamento or data), "hora_lancamento": "10:00",
        "cod_produto": sku, "cod_barra": str(sku), "quantidade": float(qtd), "valor_liquido": 0.0,
        "operacao": op, "tipo_transacao": tipo, "cancelado": cancelado, "excluido": excluido,
        "soma_relatorio": "S", "deposito": "1 - Estoque", "cod_natureza_operacao": cod_nat,
        "natureza_operacao": nat, "obs": obs, "timestamp": 1, "dt_update": pd.Timestamp(data),
    }


def cenario():
    """Compra, venda, devolução, troca, transferência A->B, ajuste, reserva, cancelado, N e C."""
    return pd.DataFrame([
        linha(A, "2026-07-01", "E", 10, tipo="J", nat="[E] COMPRA", obs="Balanço do item"),   # implantação
        linha(A, "2026-07-01", "E", 5, nat="[E] COMPRA PARA COMERCIALIZAÇÃO",
              data_lancamento="2026-07-03"),                                                      # compra (lança dia 3)
        linha(A, "2026-07-02", "S", 3, nat="[S] VENDA DE MERCADORIA"),                           # venda
        linha(A, "2026-07-02", "S", 9, nat="[S] VENDA DE MERCADORIA", cancelado="S"),            # cancelada
        linha(A, "2026-07-02", "S", 9, tipo="V", excluido="S"),                                   # excluída
        linha(A, "2026-07-04", "DS", 1, nat="[DS] DEVOLUÇÃO DE VENDA"),                          # devolução
        linha(A, "2026-07-04", "E", 1, nat="[E] - TROCA NACIONAL"),                               # troca
        linha(A, "2026-07-05", "S", 2, tipo="T", doc="77", cliente="10"),                         # transf. saída
        linha(B, "2026-07-05", "E", 2, tipo="T", doc="77", cliente="6"),                          # transf. entrada
        linha(A, "2026-07-06", "S", 1, tipo="J", obs="acerto"),                                   # ajuste -
        linha(A, "2026-07-06", "S", 1, tipo="R"),                                                 # reserva: sem efeito
        linha(A, "2026-07-06", "N", 4, tipo="S"),                                                 # neutro: sem efeito
        linha(A, "2026-07-06", "C", 4, tipo="C"),                                                 # substitutiva
        linha(A, "2026-07-07", "S", 1, tipo="T", doc="78", cliente="10"),                         # transf. sem par
    ])


class TestRegrasDeSinal(unittest.TestCase):
    def setUp(self):
        self.mov, self.cont = construir_movimento(cenario())

    def cat(self, nome):
        return self.mov[self.mov["categoria_movimento"] == nome]

    def test_filtra_cancelados_e_excluidos(self):
        self.assertEqual(self.cont["filtradas_cancelado"], 1)
        self.assertEqual(self.cont["filtradas_excluido_nao_cancelado"], 1)
        self.assertEqual(len(self.mov), 12)

    def test_sinais_e_categorias(self):
        esperado = {"ajuste": [10.0, -1.0], "compra": [5.0], "venda": [-3.0], "devolucao_cliente": [1.0],
                    "troca_cliente": [1.0], "transferencia_saida": [-2.0, -1.0],
                    "transferencia_entrada": [2.0], "reserva": [0.0], "neutro": [0.0],
                    "nota_substitutiva": [0.0]}
        for cat, qtds in esperado.items():
            self.assertEqual(sorted(self.cat(cat)["quantidade_com_sinal"].tolist()), sorted(qtds), cat)

    def test_compra_usa_data_de_lancamento(self):
        self.assertEqual(self.cat("compra")["data_movimento"].iat[0], pd.Timestamp("2026-07-03"))

    def test_implantacao_e_primeiro_balanco(self):
        impl = self.mov[self.mov["eh_implantacao"]]
        self.assertEqual(len(impl), 1)
        self.assertEqual(impl["quantidade"].iat[0], 10)

    def test_deposito_de_defeito_fica_fora_do_saldo(self):
        sai = linha(A, "2026-07-02", "S", 1, tipo="D")
        entra = linha(A, "2026-07-02", "E", 1, tipo="D")
        entra["deposito"] = "2 - Devolvidos (com defeito)"
        raw = pd.DataFrame([linha(A, "2026-07-01", "E", 3, nat="[E] COMPRA"), sai, entra])
        mov, cont = construir_movimento(raw)
        self.assertEqual(mov["quantidade_com_sinal"].sum(), 2)    # peça foi para o defeito: saiu do saldo
        self.assertEqual(cont["deposito_fora_do_saldo"], 1)

    def test_natureza_sem_baixa_nao_afeta_e_neutro_com_baixa_afeta(self):
        raw = pd.DataFrame([
            linha(A, "2026-07-01", "E", 5, cod_nat="1"),
            linha(A, "2026-07-02", "N", 2, tipo="S", cod_nat="2"),
            linha(A, "2026-07-02", "S", 1, cod_nat="3"),
        ])
        nat = pd.DataFrame({"cod_natureza_operacao": ["1", "2", "3"], "baixar_estoque": [True, True, False]})
        mov, cont = construir_movimento(raw, nat)
        self.assertEqual(mov["quantidade_com_sinal"].tolist(), [5.0, -2.0, 0.0])
        self.assertEqual(int(cont["neutro_por_tipo"]["afetam_saldo"].sum()), 1)


class TestSaldoDiario(unittest.TestCase):
    def setUp(self):
        self.mov, _ = construir_movimento(cenario())
        self.saldo = saldo_diario(self.mov, "2026-07-10")

    def serie(self, cnpj):
        return self.saldo[self.saldo["cnpj"] == cnpj].set_index("data")

    def test_saldo_final(self):
        # A: 10 + 5 - 3 + 1 (devolução) + 1 (troca) - 2 - 1 (ajuste) - 1 (transf.) = 10 ; B: 2
        self.assertEqual(self.serie(A)["saldo_fechamento"].iat[-1], 10)
        self.assertEqual(self.serie(B)["saldo_fechamento"].iat[-1], 2)

    def test_calendario_e_forward_fill(self):
        a, b = self.serie(A), self.serie(B)
        self.assertEqual(a.index.min(), pd.Timestamp("2026-07-01"))   # começa na 1ª movimentação
        self.assertEqual(b.index.min(), pd.Timestamp("2026-07-05"))
        self.assertEqual(len(a), 10)                                     # 01 a 10/07, sem buracos
        self.assertEqual(a.loc["2026-07-09", "saldo_fechamento"], 10)    # dia sem movimento repete
        self.assertEqual(a.loc["2026-07-09", "movimento_liquido"], 0)

    def test_saldo_dia_a_dia(self):
        a = self.serie(A)["saldo_fechamento"]
        esperado = {"2026-07-01": 10, "2026-07-02": 7, "2026-07-03": 12, "2026-07-04": 14,
                    "2026-07-05": 12, "2026-07-06": 11, "2026-07-07": 10}
        for d, v in esperado.items():
            self.assertEqual(a[pd.Timestamp(d)], v, d)

    def test_fluxos(self):
        a = self.serie(A)
        self.assertEqual(a["vendas_brutas"].sum(), 3)
        self.assertEqual(a["devolucoes_cliente"].sum(), 1)
        self.assertEqual(a["vendas_liquidas"].sum(), 1)          # 3 vendas - 1 devolução - 1 troca
        self.assertEqual(a["trocas_cliente"].sum(), 1)
        self.assertEqual(a["implantacao"].sum(), 10)
        self.assertEqual(a["ajustes_entrada"].sum(), 0)
        self.assertEqual(a["ajustes_saida"].sum(), 1)
        self.assertEqual((a["saldo_abertura"] + a["movimento_liquido"] == a["saldo_fechamento"]).all(), True)


class TestValidacao(unittest.TestCase):
    def test_pareamento_de_transferencias(self):
        mov, _ = construir_movimento(cenario())
        t, depara = V.parear_transferencias(mov)
        self.assertEqual(depara, {"10": B, "6": A})
        ok = t[t["situacao"] == "ok"]
        self.assertEqual(len(ok), 1)
        self.assertEqual(ok["qtd_saida"].iat[0], ok["qtd_entrada"].iat[0])
        self.assertEqual((t["qtd_entrada"] == 0).sum(), 1)       # o documento 78 não chegou em B

    def test_comparacao_com_saldo_atual(self):
        mov, _ = construir_movimento(cenario())
        saldo = saldo_diario(mov, "2026-07-10")
        t, _ = V.parear_transferencias(mov)
        atual = pd.DataFrame({"cnpj": [A, B], "cod_produto": [SKU, SKU], "estoque": [9.0, 2.0]})
        comp = V.comparar_saldo_atual(saldo, mov, atual, t)
        a = comp[comp["cnpj"] == A].iloc[0]
        self.assertFalse(a["bate"])
        self.assertEqual(a["diferenca"], 1)
        self.assertIn("reserva em aberto", a["hipotese"])        # a reserva de 1 pç explica
        self.assertTrue(comp[comp["cnpj"] == B]["bate"].iat[0])


class TestCicloDeVida(unittest.TestCase):
    def test_esgotar_sell_through_e_classificacao(self):
        raw = pd.DataFrame(
            [linha(A, "2026-07-01", "E", 4, nat="[E] COMPRA")] +
            [linha(A, f"2026-07-0{d}", "S", 1) for d in (2, 3, 4, 5)] +
            [linha(A, "2026-07-20", "E", 4, nat="[E] COMPRA")])
        mov, _ = construir_movimento(raw)
        saldo = saldo_diario(mov, "2026-07-31")
        p = CV.preparar_painel(saldo, "loja")
        m = CV.metricas(p, ["cnpj", "cod_produto"], "2026-07-31", 30, {A: pd.Timestamp("2026-06-01")}).iloc[0]
        self.assertEqual(m["data_primeira_entrada"], pd.Timestamp("2026-07-01"))
        self.assertEqual(m["dias_ate_esgotar"], 4)               # zerou em 05/07
        self.assertEqual(m["quantidade_recebida"], 8)
        self.assertEqual(m["vendas_liquidas"], 4)
        self.assertAlmostEqual(m["sell_through"], 0.5)
        self.assertAlmostEqual(m["sell_through_30d"], 0.5)       # 4 vendidas / 8 recebidas em 30 dias
        self.assertTrue(pd.isna(m["sell_through_60d"]))          # ainda não completou 60 dias
        self.assertEqual(m["dias_em_ruptura"], 15)               # 05/07 a 19/07 (repõe em 20/07)
        self.assertEqual(m["saldo_atual"], 4)
        self.assertEqual(m["dias_desde_ultima_venda"], 26)
        self.assertFalse(m["entrada_na_implantacao"])
        self.assertEqual(m["classificacao_ciclo_vida"], "esgotou_rapido")


if __name__ == "__main__":
    unittest.main()
