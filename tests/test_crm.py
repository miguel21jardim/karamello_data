"""Testes das regras do CRM (tabela de clientes e segmentos), com dados sintéticos.

Rodar da raiz do repositório:
    python -m unittest tests.test_crm -v
"""
import dataclasses
import sys
import unittest
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from crm import carteira as C  # noqa: E402
from crm import listas as L  # noqa: E402
from crm import segmentos as S  # noqa: E402
from crm.clientes import email_valido, montar_dim_cliente, normalizar_celular  # noqa: E402
from crm.config import Parametros, carregar  # noqa: E402

HOJE = pd.Timestamp("2026-12-17")
P = Parametros()
LOJAS = pd.DataFrame({"cnpj": ["M", "A"], "loja": ["1 - Matriz", "5 - Méier"], "codigo_loja": [1, 5]})
PROD = pd.DataFrame({"cod_produto": [1, 2, 3], "tamanho": ["M", "G", "Único"],
                     "categoria": ["Vestido", "Blusa", "Acessório"]})
VAZIO_AJ = pd.DataFrame(columns=["cod_cliente", "tipo"])
VAZIO_OPT = pd.DataFrame(columns=["cod_cliente"])


def cadastro(codigos, **extra):
    n = len(codigos)
    base = {"cod_cliente": codigos, "razao_cliente": [f"CLIENTE {c}" for c in codigos],
            "doc_cliente": [f"{c:011d}" for c in codigos], "cel_cliente": ["21987654321"] * n,
            "fone_cliente": [""] * n, "email_cliente": [""] * n, "data_nascimento": ["1990-05-10"] * n,
            "sexo": ["F"] * n, "bairro_cliente": [""] * n, "cidade_cliente": [""] * n,
            "classe_cliente": ["5 - MEIER"] * n, "data_cadastro": ["2026-07-01"] * n, "timestamp": [1] * n}
    base.update(extra)
    return pd.DataFrame(base)


def vendas(linhas):
    """linhas: (cod_cliente, dias_atras, valor, cod_produto, documento)."""
    return pd.DataFrame([{"cnpj": "A", "documento_id": doc, "data": HOJE - pd.Timedelta(days=d),
                          "cod_produto": prod, "cod_vendedor": 7, "cod_cliente": cli, "tipo_movimento": "Venda",
                          "quantidade": 1.0, "valor_liquido": float(v), "preco_tabela": float(v)}
                         for cli, d, v, prod, doc in linhas])


def rodar(cad, vend, alt=None, func=frozenset(), ajustes=VAZIO_AJ, optout=VAZIO_OPT, p=P):
    dim = montar_dim_cliente(cad, alt, set(func), ajustes, optout, HOJE, p)
    met = S.metricas(vend, PROD, LOJAS, HOJE, p.vip_janela_dias)
    return S.segmentar(dim, met, HOJE, p).set_index("cod_cliente")


class Contato(unittest.TestCase):
    def test_celular(self):
        self.assertEqual(normalizar_celular("(21) 98765-4321"), "21987654321")
        self.assertEqual(normalizar_celular("+55 21 98765-4321"), "21987654321")
        self.assertEqual(normalizar_celular("2187654321"), "21987654321")   # antigo, ganha o 9
        self.assertEqual(normalizar_celular("2133334444"), "")              # fixo
        self.assertEqual(normalizar_celular("21999999999"), "")             # repetido
        self.assertEqual(normalizar_celular(None), "")

    def test_email(self):
        self.assertTrue(email_valido("Maria@Gmail.com"))
        self.assertFalse(email_valido("email@email.com", invalidos=["email@email.com"]))
        self.assertFalse(email_valido("x@uorak.com", dominios=["uorak.com"]))
        self.assertFalse(email_valido("agatha.borges.1733239131@gmail.com"))
        self.assertFalse(email_valido("sem-arroba"))


class Segmentos(unittest.TestCase):
    def test_fronteiras_de_recencia(self):
        # cliente = dias desde a última compra; 2 compras (não é Nova), valores baixos e iguais (sem VIP)
        dias = [60, 61, 180, 181, 365, 366, 730, 731]
        linhas = []
        for i, d in enumerate(dias, start=10):
            linhas += [(i, d, 10, 1, f"{i}a"), (i, d + 5, 10, 1, f"{i}b")]
        p = Parametros(vip_pct=0.0001)
        s = rodar(cadastro(list(range(10, 18))), vendas(linhas), p=p)
        # vip_pct mínimo ainda pega quem está no topo; aqui todos empatam, então tira o VIP da conta
        seg = s["segmento"].astype(str).replace("VIP", "Ativa")
        esperado = ["Ativa", "Ativa", "Ativa", "Em risco", "Em risco", "Inativa", "Inativa", "Adormecida"]
        self.assertEqual(seg.tolist(), esperado)

    def test_nova_exige_uma_compra_e_sem_alterdata(self):
        cad = cadastro([1001, 1002, 1003, 1004])
        alt = pd.DataFrame({"CLI_CGC": ["00000001002"], "CLI_ATACADO": ["0"], "CLI_ULT_COMPRA": ["2025-01-10"],
                            "CLI_VENDEDOR": [""], "CLI_FILIAL": ["06"]})
        v = vendas([(1001, 10, 50, 1, "a"), (1002, 10, 50, 1, "b"), (1003, 61, 50, 1, "c"),
                    (1004, 10, 50, 1, "d"), (1004, 20, 50, 1, "e")])
        s = rodar(cad, v, alt=alt, p=Parametros(vip_pct=0.0001))
        seg = s["segmento"].astype(str).replace("VIP", "Ativa")
        self.assertEqual(seg[1001], "Nova")
        self.assertEqual(seg[1002], "Ativa")      # já comprava no Alterdata
        self.assertEqual(seg[1003], "Ativa")      # 1 compra há 61 dias
        self.assertEqual(seg[1004], "Ativa")      # 2 compras

    def test_vip_top_10_e_recente(self):
        cods = list(range(2001, 2021))           # 20 clientes, valores 100..2000
        linhas = [(c, 30, 100 * (i + 1), 1, f"v{c}") for i, c in enumerate(cods)]
        linhas.append((2020, 200, 5000, 1, "velha"))  # a maior é a 2020, mas a última compra dela é recente
        s = rodar(cadastro(cods), vendas(linhas))
        vips = sorted(s.index[s["segmento"] == "VIP"])
        self.assertEqual(vips, [2019, 2020])     # 10% de 20 = 2
        # VIP precisa da última compra até 180 dias
        linhas2 = [(c, 30, 100, 1, f"w{c}") for c in cods[:-1]] + [(2020, 200, 9000, 1, "x")]
        s2 = rodar(cadastro(cods), vendas(linhas2))
        self.assertEqual(str(s2.loc[2020, "segmento"]), "Em risco")

    def test_fora_do_crm_e_revendedora(self):
        cad = cadastro([1, 3001, 3002, 3003, 3004])
        v = vendas([(c, 10, 100, 1, f"d{c}") for c in [3001, 3002, 3003, 3004]])
        aj = pd.DataFrame({"cod_cliente": ["3003", "3004"], "tipo": ["coringa", "revendedora"]})
        opt = pd.DataFrame({"cod_cliente": ["3002"]})
        s = rodar(cad, v, func={"00000003001"}, ajustes=aj, optout=opt)
        self.assertEqual(s.loc[1, "motivo_fora"], "consumidor_final")
        self.assertEqual(s.loc[3001, "motivo_fora"], "funcionaria")
        self.assertEqual(s.loc[3002, "motivo_fora"], "optout")
        self.assertEqual(s.loc[3003, "motivo_fora"], "coringa")
        self.assertEqual(str(s.loc[3004, "segmento"]), "Revendedora")
        self.assertTrue((s.loc[[1, 3001, 3002, 3003], "segmento"].astype(str) == "Fora do CRM").all())

    def test_atacado_do_alterdata_so_com_parametro(self):
        cad = cadastro([4001])
        alt = pd.DataFrame({"CLI_CGC": ["00000004001"], "CLI_ATACADO": ["1"], "CLI_ULT_COMPRA": ["2026-05-01"],
                            "CLI_VENDEDOR": [""], "CLI_FILIAL": ["06"]})
        v = vendas([(4001, 10, 100, 1, "a")])
        self.assertNotEqual(str(rodar(cad, v, alt=alt).loc[4001, "segmento"]), "Revendedora")
        ligado = Parametros(revendedora_por_atacado_alterdata=True)
        self.assertEqual(str(rodar(cad, v, alt=alt, p=ligado).loc[4001, "segmento"]), "Revendedora")

    def test_preferencias(self):
        v = vendas([(5001, 5, 300, 1, "a"), (5001, 6, 100, 2, "b"), (5001, 7, 50, 3, "c"), (5001, 8, 300, 1, "d")])
        s = rodar(cadastro([5001]), v)
        self.assertEqual(s.loc[5001, "tamanhos_preferidos"], "M, G")      # "Único" fica de fora
        self.assertEqual(s.loc[5001, "categorias_preferidas"], "Vestido, Blusa")
        self.assertEqual(s.loc[5001, "compras"], 4)

    def test_sem_compra(self):
        s = rodar(cadastro([6001]), vendas([(9999, 5, 10, 1, "z")]))
        self.assertEqual(str(s.loc[6001, "segmento"]), "Sem compra")


class Carteira(unittest.TestCase):
    LJ = pd.DataFrame({"cnpj": ["M", "A", "B"], "loja": ["1 - Matriz", "5 - Méier", "2 - Bangu"],
                       "codigo_loja": [1, 5, 2]})
    VEND = pd.DataFrame({"cod_vendedor": [7, 8, 9, 3, 20], "nome_vendedor": ["Ana", "Bia", "Cris", "Sistema", "Duda"],
                         "ativo": [True, True, True, True, True],
                         "data_saida": [None, None, "2026-11-30", None, None]})
    PC = dataclasses.replace(P, carteira_min_cupons=1)

    def rodar(self, linhas, clientes, ajustes=None):
        """linhas: (cod_cliente, cnpj, cod_vendedor, dias_atras, valor). clientes: (cod, segmento, revendedora,
        loja_cadastro)."""
        v = pd.DataFrame([{"cnpj": cnpj, "documento_id": i, "data": HOJE - pd.Timedelta(days=d), "cod_vendedor": vd,
                           "cod_cliente": c, "tipo_movimento": "Venda", "valor_liquido": float(val)}
                          for i, (c, cnpj, vd, d, val) in enumerate(linhas)])
        seg = pd.DataFrame(clientes, columns=["cod_cliente", "segmento", "revendedora", "loja_cadastro"])
        seg["valor_janela_vip"] = seg["cod_cliente"].map(v.groupby("cod_cliente")["valor_liquido"].sum()).fillna(0)
        aj = ajustes if ajustes is not None else pd.DataFrame(columns=["cod_cliente", "cod_vendedor"])
        return C.atribuir(seg, v, self.VEND, self.LJ, aj, HOJE, self.PC).set_index("cod_cliente")

    BASE = [(10, "A", 7, 5, 100), (10, "A", 8, 20, 300),     # 10: quem mais vendeu = 8
            (11, "A", 7, 5, 100), (11, "A", 8, 10, 100),     # 11: empate, a mais recente = 7
            (13, "A", 8, 3, 50),
            (15, "A", 8, 400, 900), (15, "A", 7, 10, 100),   # 15: fora da janela de 12 meses não conta
            (12, "A", 9, 2, 80),                             # 12: vendedora desligada
            (14, "A", 3, 2, 70),                             # 14: usuário genérico
            (20, "M", 20, 2, 90),                            # 20: e-commerce
            (41, "A", 7, 2, 60),                             # 41: revendedora
            (50, "B", 9, 2, 60)]                             # 50: Bangu sem vendedora com carteira
    CLIENTES = [(c, "Ativa", False, "5 - MEIER") for c in [10, 11, 12, 13, 14, 15, 20, 50]] + [
        (30, "Inativa", False, "5 - MEIER"), (31, "Adormecida", False, "8 - MATRIZ"),
        (40, "Fora do CRM", False, None), (41, "Ativa", True, "5 - MEIER"), (60, "Sem compra", False, None)]

    def test_regras(self):
        r = self.rodar(self.BASE, self.CLIENTES)
        self.assertEqual(r.loc[10, "cod_vendedor_carteira"], 8)
        self.assertEqual(r.loc[11, "cod_vendedor_carteira"], 7)
        self.assertEqual(r.loc[15, "cod_vendedor_carteira"], 7)
        for c in [12, 14]:
            self.assertIn(r.loc[c, "cod_vendedor_carteira"], {7, 8})
            self.assertTrue(r.loc[c, "motivo_carteira"].startswith("Redistribuída"))
        self.assertEqual(r.loc[20, "tipo_carteira"], "E-commerce")
        self.assertEqual(tuple(r.loc[30, ["tipo_carteira", "loja_carteira"]]), ("Loja", "5 - Méier"))
        self.assertEqual(r.loc[31, "tipo_carteira"], "Sem loja")
        self.assertEqual(tuple(r.loc[41, ["tipo_carteira", "loja_carteira"]]), ("Loja", "5 - Méier"))
        self.assertEqual(tuple(r.loc[50, ["tipo_carteira", "loja_carteira"]]), ("Loja", "2 - Bangu"))
        self.assertNotIn(40, r.index)
        self.assertNotIn(60, r.index)
        aptas = set(C.vendedoras_aptas(pd.DataFrame([{"cnpj": "A", "documento_id": 1, "data": HOJE,
                                                      "cod_vendedor": vd, "tipo_movimento": "Venda"}
                                                     for vd in [7, 3, 9]]), self.VEND, self.LJ, HOJE, self.PC)
                    ["cod_vendedor"])
        self.assertEqual(aptas, {7})   # Sistema e desligada ficam de fora

    def test_menor_carteira(self):
        # 8 tem 3 clientes, 7 tem 1: as duas órfãs vão para a 7 até empatar
        linhas = [(c, "A", 8, 2, 10) for c in [1, 2, 3]] + [(4, "A", 7, 2, 10), (5, "A", 9, 2, 50),
                                                           (6, "A", 9, 2, 40)]
        r = self.rodar(linhas, [(c, "Ativa", False, None) for c in range(1, 7)])
        self.assertEqual(list(r.loc[[5, 6], "cod_vendedor_carteira"]), [7, 7])

    def test_ajuste_manual(self):
        aj = pd.DataFrame({"cod_cliente": ["10", "11"], "cod_vendedor": ["7", "9"]})   # 9 desligada: ignora
        r = self.rodar(self.BASE, self.CLIENTES, aj)
        self.assertEqual(r.loc[10, "cod_vendedor_carteira"], 7)
        self.assertTrue(r.loc[10, "motivo_carteira"].startswith("Ajuste manual"))
        self.assertEqual(r.loc[11, "cod_vendedor_carteira"], 7)
        self.assertFalse(r.loc[11, "motivo_carteira"].startswith("Ajuste manual"))


class Listas(unittest.TestCase):
    SEG2 = pd.Timestamp("2026-12-21")   # segunda-feira
    PL = dataclasses.replace(carregar(), listas_contatos_dia=2, listas_dias_semana=6)

    def seg(self, linhas):
        """linhas: dicts com cod_cliente e o que mudar do padrão (Ativa da vendedora 7, Méier, comprou há 30 dias)."""
        base = {"segmento": "Ativa", "tem_whatsapp": True, "tipo_carteira": "Vendedora", "cod_vendedor_carteira": 7,
                "loja_carteira": "5 - Méier", "mes_aniversario": None, "dia_aniversario": None,
                "primeira_compra": self.SEG2 - pd.Timedelta(days=30), "ultima_compra": self.SEG2 - pd.Timedelta(days=30),
                "tamanhos_preferidos": "M", "categorias_preferidas": "Vestido", "valor_janela_vip": 100.0,
                "nome": "MARIA DA SILVA", "celular": "21987654321"}
        return pd.DataFrame([{**base, **l} for l in linhas])

    def cand(self, linhas, nov=None, hist=None):
        nov = nov if nov is not None else pd.DataFrame(columns=["loja", "tamanho", "categoria", "peca"])
        hist = hist if hist is not None else pd.DataFrame(columns=["cod_cliente", "data_contato", "grupo"])
        return L.candidatas(self.seg(linhas), nov, hist, self.SEG2, self.PL).set_index("cod_cliente")

    def test_motivos_e_prioridade(self):
        nov = pd.DataFrame({"loja": ["5 - Méier"], "tamanho": ["M"], "categoria": ["Vestido"], "peca": ["Vestido Flor"]})
        c = self.cand([
            {"cod_cliente": 1, "mes_aniversario": 12, "dia_aniversario": 23,                 # quarta
             "ultima_compra": self.SEG2 - pd.Timedelta(days=118)},                          # e marco: aniversário ganha
            {"cod_cliente": 2, "mes_aniversario": 12, "dia_aniversario": 27},                # domingo -> sábado
            {"cod_cliente": 3, "segmento": "Nova", "primeira_compra": self.SEG2 - pd.Timedelta(days=3)},
            {"cod_cliente": 4, "segmento": "Nova", "primeira_compra": self.SEG2 - pd.Timedelta(days=25)},
            {"cod_cliente": 5},                                                              # chegou no tamanho
            {"cod_cliente": 6, "ultima_compra": self.SEG2 - pd.Timedelta(days=178),           # marco de 180
             "tamanhos_preferidos": "G"},
            {"cod_cliente": 7, "segmento": "Inativa", "tipo_carteira": "Loja"},
            {"cod_cliente": 8, "tem_whatsapp": False, "mes_aniversario": 12, "dia_aniversario": 22},
            {"cod_cliente": 9, "segmento": "Revendedora", "mes_aniversario": 12, "dia_aniversario": 22},
            {"cod_cliente": 10, "categorias_preferidas": "Blusa"},                           # categoria não bate
        ], nov=nov)
        self.assertEqual(c.loc[1, "motivo"], "aniversario")
        self.assertEqual(c.loc[1, "dia_pref"], 2)
        self.assertEqual(c.loc[2, "dia_pref"], 5)
        self.assertEqual(c.loc[3, "motivo"], "agradecimento")
        self.assertEqual(c.loc[4, "motivo"], "segunda_compra")
        self.assertEqual((c.loc[5, "motivo"], c.loc[5, "peca_sugerida"]), ("chegou_tamanho", "Vestido Flor"))
        self.assertEqual((c.loc[6, "motivo"], c.loc[6, "marco"]), ("marco", 180))
        self.assertEqual(c.loc[7, "motivo"], "reativacao")
        for k in [8, 9, 10]:
            self.assertNotIn(k, c.index)

    def test_intervalo_de_14_dias(self):
        hist = pd.DataFrame({"cod_cliente": [1, 2, 3], "grupo": ["lista", "controle", "lista"],
                             "data_contato": [self.SEG2 - pd.Timedelta(days=5)] * 2 + [self.SEG2 - pd.Timedelta(days=14)]})
        c = self.cand([{"cod_cliente": k, "segmento": "Inativa"} for k in [1, 2, 3]], hist=hist)
        self.assertEqual(sorted(c.index), [2, 3])   # controle não bloqueia; 14 dias já pode

    def test_limite_e_carteira_da_loja(self):
        p = dataclasses.replace(self.PL, listas_dias_semana=1)                # 2 contatos por semana por dona
        linhas = ([{"cod_cliente": k, "segmento": "Inativa"} for k in [1, 2, 3]] +
                  [{"cod_cliente": 4, "segmento": "Inativa", "cod_vendedor_carteira": 8}] +
                  [{"cod_cliente": k, "segmento": "Inativa", "tipo_carteira": "Loja", "cod_vendedor_carteira": None}
                   for k in [5, 6, 7]])
        cand = L.candidatas(self.seg(linhas), pd.DataFrame(), pd.DataFrame(), self.SEG2, p)
        d = L.distribuir(cand, {"5 - Méier": [7, 8]}, p).set_index("cod_cliente")
        self.assertEqual(d["dono"].value_counts().to_dict(), {"V7": 2, "V8": 2})
        self.assertEqual((d["dono"] == "V8").sum(), 2)                        # 8 recebe 1 da loja
        self.assertEqual(len(d), 4)

    def test_dia_preferido_e_lotacao(self):
        self.assertEqual(L._escolher_dia([2, 0, 0], 0, 2), 1)
        self.assertEqual(L._escolher_dia([0, 2, 2], 2, 2), 0)
        self.assertEqual(L._escolher_dia([1, 0, 1], None, 2), 1)

    def test_controle_reproduzivel_e_link(self):
        lst = pd.DataFrame({"cod_cliente": range(1, 1001)})
        a = L.sortear_controle(lst, self.SEG2, 0.10)
        self.assertTrue(a.equals(L.sortear_controle(lst.sample(frac=1, random_state=1).sort_index(), self.SEG2, 0.10)))
        self.assertTrue(0.07 < a.mean() < 0.13)
        self.assertEqual(L.link_whatsapp("21987654321", "Oi, Ana!"), "https://wa.me/5521987654321?text=Oi%2C%20Ana%21")
        self.assertEqual(L.nome_peca("SAIA FLOR MARINHO GG", "GG"), "Saia flor marinho")


class Config(unittest.TestCase):
    def test_yaml_do_repositorio(self):
        p = carregar()
        self.assertEqual((p.dias_nova, p.dias_ativa, p.dias_em_risco, p.dias_inativa), (60, 180, 365, 730))
        self.assertEqual(p.vip_pct, 0.10)


if __name__ == "__main__":
    unittest.main()
