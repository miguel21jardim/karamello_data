"""Testes das regras da proposta de transferência (pedido T1 v2), com dados sintéticos.

Rodar da raiz do repositório:
    python -m unittest tests.test_transferencias -v
"""
import datetime as dt
import sys
import unittest
from pathlib import Path

import numpy as np
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from transferencias import alocacao as A  # noqa: E402
from transferencias import regras as R  # noqa: E402
from transferencias.config import Parametros  # noqa: E402

HOJE = dt.date(2026, 11, 30)
MAT, ME, CX, TJ = "M", "ME", "CX", "TJ"   # Matriz, Méier (1º), Caxias (2º), Tijuca (3º)
LOJAS = pd.DataFrame({"cnpj": [MAT, ME, CX, TJ], "codigo_loja": [1, 5, 3, 7],
                      "loja": ["Matriz", "Méier", "Caxias", "Tijuca"], "fisica": [False, True, True, True]})
# referência X com 4 tamanhos; Y com 1
PROD = pd.DataFrame({"cod_produto": [1, 2, 3, 4, 9], "referencia": ["X", "X", "X", "X", "Y"],
                     "nome": ["BLUSA X P", "BLUSA X M", "BLUSA X G", "BLUSA X GG", "SAIA Y"],
                     "cor": ["PRETO"] * 5, "tamanho": ["P", "M", "G", "GG", "U"],
                     "ordem_tamanho": [1, 2, 3, 4, 1], "categoria": ["Blusa"] * 4 + ["Saia"],
                     "colecao": ["V26"] * 5, "id_colecao": [7] * 5, "preco_original": [100.0] * 5})


def vendas(linhas):
    """linhas: (cnpj, cod_produto, dias_atras, qtd)."""
    return pd.DataFrame([{"cnpj": c, "cod_produto": s, "data": pd.Timestamp(HOJE) - pd.Timedelta(days=d),
                          "tipo_movimento": "Venda", "quantidade": float(q), "valor_liquido": 100.0 * q}
                         for c, s, d, q in linhas])


def estoque(linhas):
    return pd.DataFrame([{"cnpj": c, "cod_produto": s, "estoque": float(q), "custo_medio": 30.0,
                          "preco_venda": 100.0} for c, s, q in linhas])


def entradas(linhas):
    """linhas: (cnpj, cod_produto, dias_atras, origem)."""
    return pd.DataFrame([{"cnpj": c, "cod_produto": s, "data": pd.Timestamp(HOJE) - pd.Timedelta(days=d),
                          "origem": o} for c, s, d, o in linhas])


SEM_TRANSF = pd.DataFrame(columns=["cnpj_origem", "cnpj_destino", "documento", "serie", "cod_produto",
                                   "qtd_saida", "data_saida", "qtd_entrada", "data_entrada"]).astype(
    {"qtd_saida": float, "qtd_entrada": float, "data_saida": "datetime64[ns]", "data_entrada": "datetime64[ns]"})


def rodar(v, e, ent, transf=SEM_TRANSF, p=None):
    p = p or Parametros()
    jan = R.vendas_na_janela(v, HOJE, p.janela_venda_dias)
    rl = R.ranking_lojas(jan, LOJAS)
    rp = R.ranking_produtos(jan, PROD)
    tr, sp = R.pendencias_transferencia(transf, HOJE, p.dias_transito)
    sku = R.estado_sku(e, tr, sp)
    novas = R.referencias_novas(ent, PROD, HOJE, p.dias_peca_nova)
    env = R.bloqueios_vai_e_volta(transf, PROD, HOJE, p.dias_anti_vai_e_volta)
    est = R.estado_referencia(sku, v, ent, PROD, LOJAS, rl, HOJE, p, novas)
    res = A.alocar(est, sku, PROD, rp, env, jan.groupby("cod_produto")["quantidade"].sum().to_dict(), p)
    return est, res, sku


def ranking_base():
    """Méier 60 peças, Caxias 30, Tijuca 10 (referência Y), para fixar o ranking de lojas."""
    return [(ME, 9, 5, 60), (CX, 9, 5, 30), (TJ, 9, 5, 10)]


ENT_VELHA = [(c, s, 100, "Implantação") for c in (MAT, ME, CX, TJ) for s in (1, 2, 3, 4, 9)]


class TestRegras(unittest.TestCase):
    def test_arredondamento_meio_para_cima(self):
        self.assertEqual(R.arred(2.5), 3)
        self.assertEqual(R.arred(2.49), 2)

    def test_cobertura(self):
        c = R.cobertura([10, 5, 0], [0.5, 0, 0])
        self.assertEqual(c[0], 20)
        self.assertTrue(np.isinf(c[1]))
        self.assertEqual(c[2], 0)

    def test_ranking_lojas_matriz_fora(self):
        rl = R.ranking_lojas(vendas(ranking_base() + [(MAT, 9, 5, 999)]), LOJAS)
        self.assertEqual(rl["loja"].tolist(), ["Méier", "Caxias", "Tijuca"])
        self.assertEqual(rl["posicao"].tolist(), [1, 2, 3])

    def test_ranking_produtos_empate_por_faturamento(self):
        v = vendas([(ME, 1, 1, 5), (ME, 9, 1, 5)])
        v.loc[v["cod_produto"] == 9, "valor_liquido"] = 999
        rp = R.ranking_produtos(v, PROD).set_index("referencia")
        self.assertEqual(rp.loc["Y", "pos_geral"], 1)
        self.assertEqual(rp.loc["X", "pos_geral"], 2)

    def test_transito_conta_no_destino_e_sem_par_vira_dado_ruim(self):
        t = pd.DataFrame([
            {"cnpj_origem": TJ, "cnpj_destino": ME, "documento": "1", "serie": "D", "cod_produto": 1,
             "qtd_saida": 2.0, "data_saida": pd.Timestamp(HOJE) - pd.Timedelta(days=3), "qtd_entrada": 0.0,
             "data_entrada": pd.NaT},
            {"cnpj_origem": TJ, "cnpj_destino": CX, "documento": "2", "serie": "D", "cod_produto": 2,
             "qtd_saida": 1.0, "data_saida": pd.Timestamp(HOJE) - pd.Timedelta(days=20), "qtd_entrada": 0.0,
             "data_entrada": pd.NaT}])
        tr, sp = R.pendencias_transferencia(t, HOJE, 7)
        self.assertEqual(tr.set_index(["cnpj", "cod_produto"])["transito"].to_dict(), {(ME, 1): 2})
        self.assertEqual(len(sp), 1)
        sku = R.estado_sku(estoque([(TJ, 2, 3), (CX, 2, 0)]), tr, sp).set_index(["cnpj", "cod_produto"])
        self.assertTrue(sku.loc[(TJ, 2), "bloqueado"])
        self.assertEqual(sku.loc[(TJ, 2), "transferivel"], 0)
        self.assertEqual(sku.loc[(ME, 1), "estoque_cob"], 2)


class TestAlocacao(unittest.TestCase):
    def test_parada_desce_para_loja_de_cima_ate_o_alvo(self):
        # Méier vende X (15 em 30d = 0,5/dia) e tem 2: precisa 40*0,5-2 = 18. Tijuca tem 6 parados.
        v = vendas(ranking_base() + [(ME, 1, 3, 15)])
        e = estoque([(ME, 1, 2), (TJ, 1, 1), (TJ, 2, 2), (TJ, 3, 2), (TJ, 4, 1)])
        est, res, _ = rodar(v, e, entradas(ENT_VELHA))
        tipos = est.set_index(["referencia", "loja"])["tipo"]
        self.assertEqual(tipos[("X", "Tijuca")], R.PARADA)
        self.assertEqual(tipos[("X", "Méier")], R.RECEPTORA)
        self.assertEqual(res.linhas["pecas"].sum(), 6)            # Tijuca cede tudo
        self.assertTrue((res.linhas["cnpj_destino"] == ME).all())
        f = res.falta.set_index(["referencia", "cnpj"])["falta"]
        self.assertEqual(int(f[("X", ME)]), 12)                  # 18 - 6

    def test_matriz_cede_primeiro(self):
        v = vendas(ranking_base() + [(ME, 1, 3, 15)])
        e = estoque([(ME, 1, 2), (MAT, 1, 3), (TJ, 2, 30), (CX, 1, 10)])
        est, res, _ = rodar(v, e, entradas(ENT_VELHA))
        me = res.linhas[res.linhas["cnpj_destino"] == ME]
        self.assertEqual(me.iloc[0]["cnpj_origem"], MAT)
        self.assertEqual(me.groupby("cnpj_origem")["pecas"].sum().to_dict(), {MAT: 3, TJ: 15})

    def test_r4_excesso_de_loja_de_cima_nao_desce(self):
        # Méier com excesso de X; Tijuca vende X e está sem estoque: não pode receber do Méier.
        v = vendas(ranking_base() + [(ME, 1, 3, 3), (TJ, 1, 3, 15)])
        e = estoque([(ME, 1, 40)])
        est, res, _ = rodar(v, e, entradas(ENT_VELHA))
        self.assertEqual(est.set_index(["referencia", "loja"])["tipo"][("X", "Méier")], R.EXCESSO)
        self.assertTrue(res.linhas.empty)
        self.assertGreaterEqual(res.bloqueios["R4 sentido proibido"], 1)

    def test_r4_excecao_parada_em_cima_para_loja_que_vende(self):
        v = vendas(ranking_base() + [(TJ, 1, 3, 15)])
        e = estoque([(ME, 1, 4)])
        est, res, _ = rodar(v, e, entradas(ENT_VELHA))
        self.assertEqual(res.linhas["pecas"].sum(), 4)
        self.assertTrue(res.linhas["excecao_r4"].all())

    def test_r3_excesso_cede_so_o_que_passa_do_alvo(self):
        # Tijuca vende 3 em 30d (0,1/dia): alvo 4 peças; tem 10 -> cede 6.
        v = vendas(ranking_base() + [(TJ, 1, 3, 3), (ME, 1, 3, 30)])
        e = estoque([(TJ, 1, 10)])
        est, res, _ = rodar(v, e, entradas(ENT_VELHA))
        self.assertEqual(est.set_index(["referencia", "loja"])["oferta"][("X", "Tijuca")], 6)
        self.assertEqual(res.linhas["pecas"].sum(), 6)

    def test_r2_loja_mais_alta_atendida_primeiro(self):
        v = vendas(ranking_base() + [(ME, 1, 3, 15), (CX, 1, 3, 15)])
        e = estoque([(TJ, 1, 5)])
        _, res, _ = rodar(v, e, entradas(ENT_VELHA))
        self.assertEqual(res.linhas.groupby("cnpj_destino")["pecas"].sum().to_dict(), {ME: 5})

    def test_demanda_estimada_para_loja_sem_estoque(self):
        # Caxias nunca teve X; a rede vende X: Caxias vira receptora pela participação dela.
        v = vendas(ranking_base() + [(ME, 1, 3, 30)])
        e = estoque([(ME, 1, 100), (TJ, 1, 10)])
        est, _, _ = rodar(v, e, entradas(ENT_VELHA))
        cx = est.set_index(["referencia", "loja"]).loc[("X", "Caxias")]
        self.assertTrue(cx["demanda_estimada"])
        self.assertAlmostEqual(cx["demanda"], 1.0 * 30 / 130, places=6)   # 30/30 x participação 30/130
        self.assertEqual(cx["tipo"], R.RECEPTORA)
        self.assertEqual(cx["necessidade"], 9)                             # 40 x 0,23 = 9,2

    def test_r5_peca_nova_nao_mexe(self):
        v = vendas(ranking_base() + [(ME, 1, 1, 15)])
        e = estoque([(TJ, 1, 5)])
        ent = entradas([x for x in ENT_VELHA if x[1] == 9] + [(TJ, 1, 3, "Compra"), (ME, 1, 3, "Compra")])
        est, res, _ = rodar(v, e, ent)
        self.assertTrue((est.loc[est["referencia"] == "X", "tipo"] == R.NOVA).all())
        self.assertTrue(res.linhas.empty)

    def test_r5_recem_recebida_nao_cede(self):
        v = vendas(ranking_base() + [(ME, 1, 3, 15)])
        e = estoque([(TJ, 1, 5)])
        ent = entradas(ENT_VELHA + [(TJ, 1, 5, "Transferência")])
        est, res, _ = rodar(v, e, ent)
        self.assertNotEqual(est.set_index(["referencia", "loja"])["tipo"][("X", "Tijuca")], R.PARADA)
        self.assertTrue(res.linhas.empty)

    def test_r5_vai_e_volta(self):
        # Méier mandou X para Tijuca há 10 dias: Tijuca não devolve para o Méier.
        v = vendas(ranking_base() + [(ME, 1, 3, 15)])
        e = estoque([(TJ, 1, 5)])
        t = pd.DataFrame([{"cnpj_origem": ME, "cnpj_destino": TJ, "documento": "1", "serie": "D",
                           "cod_produto": 1, "qtd_saida": 5.0, "data_saida": pd.Timestamp(HOJE) - pd.Timedelta(days=40),
                           "qtd_entrada": 5.0, "data_entrada": pd.Timestamp(HOJE) - pd.Timedelta(days=40)}])
        _, res, _ = rodar(v, e, entradas(ENT_VELHA), t)
        self.assertEqual(res.linhas["pecas"].sum(), 5)             # 40 dias atrás: fora da janela
        t[["data_saida", "data_entrada"]] = pd.Timestamp(HOJE) - pd.Timedelta(days=20)
        _, res, _ = rodar(v, e, entradas(ENT_VELHA), t)
        self.assertFalse((res.linhas["cnpj_destino"] == ME).any())
        self.assertEqual(res.bloqueios["R5 vai-e-volta"], 1)

    def test_saldo_negativo_nao_sai_nem_entra(self):
        v = vendas(ranking_base() + [(ME, 1, 3, 15)])
        e = estoque([(TJ, 1, -2), (TJ, 2, 3), (ME, 3, -1), (TJ, 3, 3), (CX, 1, 10)])
        _, res, _ = rodar(v, e, entradas(ENT_VELHA))
        me = res.linhas[res.linhas["cnpj_destino"] == ME]
        tj = res.linhas[res.linhas["cnpj_origem"] == TJ]
        self.assertNotIn(1, tj["cod_produto"].tolist())            # negativo na origem
        self.assertNotIn(3, me["cod_produto"].tolist())            # negativo no destino
        self.assertEqual(me.loc[me["cnpj_origem"] == TJ, "pecas"].sum(), 3)   # só o SKU 2 da Tijuca

    def test_escolhe_primeiro_o_tamanho_que_falta_no_destino(self):
        env = A.escolher_skus(2, {1: 5, 2: 5}, {1: 3, 2: 0}, {1: 10, 2: 1}, set())
        self.assertEqual(env, {2: 2})
        env = A.escolher_skus(3, {1: 5, 2: 5, 3: 5}, {}, {1: 1, 2: 9, 3: 5}, set())
        self.assertEqual(env, {2: 1, 3: 1, 1: 1})

    def test_nunca_tira_mais_que_o_saldo(self):
        v = vendas(ranking_base() + [(ME, s, 3, 30) for s in (1, 2, 3, 4)])
        e = estoque([(TJ, 1, 1), (TJ, 2, 2), (CX, 3, 1), (MAT, 4, 2)])
        _, res, sku = rodar(v, e, entradas(ENT_VELHA))
        tirado = res.linhas.groupby(["cnpj_origem", "cod_produto"])["pecas"].sum()
        saldo = sku.set_index(["cnpj", "cod_produto"])["transferivel"]
        for k, q in tirado.items():
            self.assertLessEqual(q, saldo[k])


if __name__ == "__main__":
    unittest.main()
