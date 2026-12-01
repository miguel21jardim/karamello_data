"""Testes das regras da proposta de transferência (pedido T1 v3.1), com dados sintéticos.

Rodar da raiz do repositório:
    python -m unittest tests.test_transferencias -v
"""
import datetime as dt
import sys
import unittest
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import proposta_transferencia as PT  # noqa: E402
from transferencias import alocacao as A  # noqa: E402
from transferencias import base as B  # noqa: E402
from transferencias import regras as R  # noqa: E402
from transferencias.config import Parametros  # noqa: E402

HOJE = dt.date(2026, 11, 30)
MAT, ME, CX, TJ = "M", "ME", "CX", "TJ"   # Matriz, Méier (1º), Caxias (2º), Tijuca (3º)
LOJAS = pd.DataFrame({"cnpj": [MAT, ME, CX, TJ], "codigo_loja": [1, 5, 3, 7],
                      "loja": ["Matriz", "Méier", "Caxias", "Tijuca"], "fisica": [False, True, True, True]})
# referência X com 4 tamanhos; Y com 1 (Y só fixa o ranking de lojas)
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


def transf(linhas):
    """linhas: (origem, destino, cod_produto, dias_atras, qtd_saida, qtd_entrada)."""
    return pd.DataFrame([{"cnpj_origem": o, "cnpj_destino": d, "documento": "1", "serie": "D", "cod_produto": s,
                          "qtd_saida": float(qs), "data_saida": pd.Timestamp(HOJE) - pd.Timedelta(days=dias),
                          "qtd_entrada": float(qe), "data_entrada": pd.NaT}
                         for o, d, s, dias, qs, qe in linhas]).astype({"data_entrada": "datetime64[ns]"})


SEM_TRANSF = pd.DataFrame(columns=["cnpj_origem", "cnpj_destino", "documento", "serie", "cod_produto",
                                   "qtd_saida", "data_saida", "qtd_entrada", "data_entrada"]).astype(
    {"qtd_saida": float, "qtd_entrada": float, "data_saida": "datetime64[ns]", "data_entrada": "datetime64[ns]"})
ENT_VELHA = [(c, s, 100, "Implantação") for c in (MAT, ME, CX, TJ) for s in (1, 2, 3, 4, 9)]
RANKING = [(ME, 9, 5, 60), (CX, 9, 5, 30), (TJ, 9, 5, 10)]   # Méier 60, Caxias 30, Tijuca 10 (referência Y)


def rodar(v, e, ent=None, tr=SEM_TRANSF, p=None, estoque_real=False):
    p = p or Parametros()
    v = vendas(RANKING + v)
    e = estoque(e)
    ent = entradas(ENT_VELHA + (ent or []))
    jan = R.vendas_na_janela(v, HOJE, p.janela_venda_dias)
    rl = R.ranking_lojas(jan, LOJAS)
    t_, sp = R.pendencias_transferencia(tr, HOJE, p.dias_transito)
    sku = R.estado_sku(e, t_, sp)
    novas = R.referencias_novas(ent, PROD, HOJE, p.dias_peca_nova)
    recem = R.recem_recebidas(ent, PROD, LOJAS, HOJE, p.dias_recem_recebida)
    env = R.bloqueios_vai_e_volta(tr, PROD, HOJE, p.dias_anti_vai_e_volta)
    t = R.tabela_sku(sku, jan, PROD, LOJAS, rl, novas, recem)
    r1 = A.alocar_entre_lojas(t, env, p)
    r2 = A.alocar_matriz(t, env, p, base=None if estoque_real else r1.depois)
    return t, r1, r2


def movs(r):
    """{(origem, destino, sku): peças}."""
    return {(o, d, s): int(q) for o, d, s, q in
            zip(r.linhas["cnpj_origem"], r.linhas["cnpj_destino"], r.linhas["cod_produto"], r.linhas["pecas"])}


class TestRegras(unittest.TestCase):
    def test_ranking_lojas_matriz_fora(self):
        rl = R.ranking_lojas(vendas(RANKING + [(MAT, 9, 1, 500)]), LOJAS)
        self.assertEqual(rl["cnpj"].tolist(), [ME, CX, TJ])

    def test_teto_de_venda_minimo_1(self):
        self.assertEqual(R.teto_venda([0, 1, 4]).tolist(), [1, 1, 4])

    def test_transito_conta_no_destino_e_sem_par_vira_dado_ruim(self):
        tr = transf([(TJ, ME, 1, 3, 2, 0), (TJ, CX, 2, 20, 1, 0)])
        t_, sp = R.pendencias_transferencia(tr, HOJE, 7)
        self.assertEqual(t_.set_index(["cnpj", "cod_produto"])["transito"].to_dict(), {(ME, 1): 2})
        self.assertEqual(len(sp), 1)
        sku = R.estado_sku(estoque([(TJ, 2, 3), (CX, 2, 0)]), t_, sp).set_index(["cnpj", "cod_produto"])
        self.assertTrue(sku.loc[(TJ, 2), "bloqueado"])
        self.assertEqual(sku.loc[(TJ, 2), "transferivel"], 0)
        self.assertEqual(sku.loc[(ME, 1), "atual"], 2)


class TestLojaLoja(unittest.TestCase):
    def caso(self, o, d):
        """Tijuca (3º) com O, Méier (1º) com D e Teto alto."""
        e = [(TJ, 1, o)] + ([(ME, 1, d)] if d else [])
        _, r1, _ = rodar([(ME, 1, 3, 20)], e)
        return int(r1.linhas["pecas"].sum())

    def test_exemplos_do_l2(self):
        self.assertEqual(self.caso(5, 1), 2)
        self.assertEqual(self.caso(3, 1), 1)
        self.assertEqual(self.caso(2, 2), 0)
        self.assertEqual(self.caso(1, 0), 0)

    def test_teto_de_venda_limita(self):
        _, r1, _ = rodar([(ME, 1, 3, 2)], [(TJ, 1, 10)])
        self.assertEqual(movs(r1), {(TJ, ME, 1): 2})

    def test_destino_que_nao_vendeu_o_sku_nao_recebe(self):
        _, r1, _ = rodar([(ME, 2, 3, 5)], [(TJ, 1, 10)])          # Méier vendeu o M, não o P
        self.assertTrue(r1.linhas.empty)

    def test_nunca_desce_no_ranking(self):
        _, r1, _ = rodar([(TJ, 1, 3, 5)], [(ME, 1, 10)])
        self.assertTrue(r1.linhas.empty)

    def test_maior_diferenca_primeiro(self):
        _, r1, _ = rodar([(ME, 1, 3, 10)], [(CX, 1, 4), (TJ, 1, 6)])
        self.assertEqual(movs(r1), {(TJ, ME, 1): 3})

    def test_empate_tira_da_mais_baixa_no_ranking(self):
        _, r1, _ = rodar([(ME, 1, 3, 10)], [(CX, 1, 4), (TJ, 1, 4)])
        self.assertEqual(movs(r1), {(TJ, ME, 1): 2, (CX, ME, 1): 1})

    def test_loja_que_cedeu_nao_recebe_o_mesmo_sku(self):
        _, r1, _ = rodar([(ME, 1, 3, 10), (CX, 1, 3, 10)], [(CX, 1, 10), (TJ, 1, 9)])
        m = movs(r1)
        self.assertEqual(m, {(CX, ME, 1): 5, (TJ, ME, 1): 2})
        self.assertNotIn(CX, r1.linhas["cnpj_destino"].tolist())

    def test_l4_recem_recebida_nao_cede(self):
        _, r1, _ = rodar([(ME, 1, 3, 10)], [(TJ, 1, 6)], ent=[(TJ, 2, 5, "Transferência")])
        self.assertTrue(r1.linhas.empty)

    def test_c3_referencia_nova(self):
        p = Parametros()
        ent = [(c, s, 3, "Compra") for c in (MAT, ME, CX, TJ) for s in (1, 2, 3, 4)]
        v = vendas(RANKING + [(ME, 1, 1, 10)])
        e = estoque([(TJ, 1, 6)])
        ent_ = entradas(ent + [(c, 9, 100, "Implantação") for c in (MAT, ME, CX, TJ)])
        jan = R.vendas_na_janela(v, HOJE, 30)
        sku = R.estado_sku(e, *R.pendencias_transferencia(SEM_TRANSF, HOJE, 7))
        t = R.tabela_sku(sku, jan, PROD, LOJAS, R.ranking_lojas(jan, LOJAS),
                         R.referencias_novas(ent_, PROD, HOJE, 7), set())
        self.assertTrue(A.alocar_entre_lojas(t, R.bloqueios_vai_e_volta(SEM_TRANSF, PROD, HOJE, 30), p)
                        .linhas.empty)

    def test_c3_vai_e_volta_destino_que_enviou_nao_recebe(self):
        tr = transf([(ME, CX, 2, 10, 1, 1)])                       # Méier mandou X (tamanho M) para Caxias
        _, r1, _ = rodar([(ME, 1, 3, 10)], [(TJ, 1, 6)], tr=tr)
        self.assertTrue(r1.linhas.empty)

    def test_c3_saldo_negativo_nao_sai_nem_entra(self):
        _, r1, _ = rodar([(ME, 1, 3, 10)], [(TJ, 1, 6), (ME, 1, -1)])
        self.assertTrue(r1.linhas.empty)

    def test_transito_conta_em_d(self):
        tr = transf([(CX, ME, 1, 2, 2, 0)])                        # 2 peças a caminho do Méier
        _, r1, _ = rodar([(ME, 1, 3, 10)], [(TJ, 1, 5), (CX, 1, 0)], tr=tr)
        self.assertEqual(movs(r1), {(TJ, ME, 1): 1})              # (5 − 2) ÷ 2


class TestMatriz(unittest.TestCase):
    def test_m1_m2_m4_destino_zerado_ate_o_teto_pelo_ranking(self):
        _, _, r2 = rodar([(ME, 1, 3, 2), (CX, 1, 3, 2)], [(MAT, 1, 3)])
        self.assertEqual(movs(r2), {(MAT, ME, 1): 2, (MAT, CX, 1): 1})
        self.assertEqual(r2.barrados["M4 Matriz sem peças para todas"], 0)

    def test_m1_destino_com_peca_nao_recebe(self):
        _, _, r2 = rodar([(ME, 1, 3, 5)], [(MAT, 1, 10), (ME, 1, 1)])
        self.assertTrue(r2.linhas.empty)

    def test_m3_matriz_cede_a_ultima_peca(self):
        _, _, r2 = rodar([(ME, 1, 3, 5)], [(MAT, 1, 1)])
        self.assertEqual(movs(r2), {(MAT, ME, 1): 1})

    def test_m5_considera_o_relatorio_1(self):
        e = [(MAT, 1, 10), (TJ, 1, 6)]
        _, r1, r2 = rodar([(ME, 1, 3, 5)], e)
        self.assertEqual(movs(r1), {(TJ, ME, 1): 3})
        self.assertTrue(r2.linhas.empty)                          # o Méier já recebe da Tijuca
        _, _, r2 = rodar([(ME, 1, 3, 5)], e, estoque_real=True)
        self.assertEqual(movs(r2), {(MAT, ME, 1): 5})

    def test_teto_somando_os_dois_relatorios(self):
        t, r1, r2 = rodar([(ME, 1, 3, 3), (CX, 1, 3, 4), (ME, 2, 3, 2)],
                          [(MAT, 1, 10), (MAT, 2, 10), (TJ, 1, 8), (TJ, 2, 1)])
        rec = pd.concat([r1.linhas, r2.linhas]).groupby(["cnpj_destino", "cod_produto"])["pecas"].sum()
        ti = t.set_index(["cnpj", "cod_produto"])
        for k, q in rec.items():
            self.assertLessEqual(ti["atual"].get(k, 0) + q, ti["teto"][k])


class TestEntrega(unittest.TestCase):
    def test_ponta_a_ponta_sem_falha_e_sem_cobertura(self):
        v = vendas(RANKING + [(ME, 1, 3, 4), (CX, 1, 3, 2), (ME, 2, 3, 2), (CX, 3, 3, 1)])
        b = B.Base(data_ref=HOJE, lojas=LOJAS, produtos=PROD,
                   estoque=estoque([(TJ, 1, 8), (MAT, 2, 5), (MAT, 3, 2), (CX, 1, 1)]),
                   vendas=v, entradas=entradas(ENT_VELHA), transferencias=SEM_TRANSF,
                   fora_cadastro=pd.DataFrame(columns=["cnpj", "cod_produto", "estoque"]))
        ent = PT.calcular(Parametros(), b)
        todas = pd.concat([ent.lojas.conferencias, ent.matriz.conferencias, ent.conferencias])
        self.assertFalse((todas["Status"] == "FALHA").any(), todas[todas["Status"] == "FALHA"].to_string())
        self.assertEqual(ent.lojas.pecas, 5)                      # Tijuca → Méier 4 (Teto 4), → Caxias 1 (Teto 2)
        self.assertEqual(ent.matriz.pecas, 3)                     # Méier M 2 + Caxias G 1
        self.assertEqual(ent.lojas.separacao["Quantidade"].sum(), ent.lojas.pecas)
        for rel in (ent.lojas, ent.matriz):
            for df in [rel.proposta, rel.separacao] + [x for _, x in rel.resumo]:
                self.assertFalse(any("cobertura" in str(c).lower() for c in df.columns))


if __name__ == "__main__":
    unittest.main()
