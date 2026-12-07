"""Testes da limpeza de saídas com data (limpar_saidas.py). Rodar: python -m unittest tests.test_retencao -v"""
import datetime as dt
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import limpar_saidas as L  # noqa: E402

HOJE = dt.date(2026, 12, 7)
REGRA = {"manter_dias": 3, "manter_fechamento_mes": False, "tipo_obsoleto_dias": 30}


class Base(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp = Path(self._tmp.name)
        self.gold = self.tmp / "gold"
        self.logs = self.tmp / "logs"

    def tearDown(self):
        self._tmp.cleanup()

    def criar(self, pasta: str, *nomes: str) -> Path:
        p = self.gold / pasta
        p.mkdir(parents=True, exist_ok=True)
        for n in nomes:
            (p / n).write_text("x")
        return p

    def restantes(self, pasta: str) -> list[str]:
        return sorted(f.name for f in (self.gold / pasta).iterdir() if f.is_file())

    def cfg(self, relatorios=None, logs=None) -> dict:
        arq = self.tmp / "r.yaml"
        import yaml
        arq.write_text(yaml.safe_dump({"padrao": REGRA, "relatorios": relatorios or {}, "logs": logs or {}}),
                       encoding="utf-8")
        return L.carregar_config(arq)


class TestPadraoNome(unittest.TestCase):
    def test_tipo_e_data(self):
        m = L.PADRAO_ARQUIVO.match("relatorio_karamello_2026-12-07.xlsx")
        self.assertEqual((m["tipo"], m["data"]), ("relatorio_karamello", "2026-12-07"))

    def test_mes_do_comparativo_sai_do_tipo(self):
        m = L.PADRAO_ARQUIVO.match("comparativo_diario_2026-12_2026-12-06.pdf")
        self.assertEqual((m["tipo"], m["data"]), ("comparativo_diario", "2026-12-06"))

    def test_nome_fixo_nao_casa(self):
        for nome in ["01_ranking_produtos.xlsx", "ciclo_vida_produto.xlsx", "x_2026-12-07.parquet",
                     "relatorio_2026-12-07.xlsx.tmp"]:
            self.assertIsNone(L.PADRAO_ARQUIVO.match(nome), nome)


class TestDecisao(Base):
    def apagados(self, pasta, regra=REGRA, hoje=HOJE):
        return [a.caminho.name for a in L.a_apagar(L.arquivos_com_data(self.gold / pasta), regra, hoje)]

    def test_janela_de_dias_e_mais_recente(self):
        self.criar("r", *[f"rel_2026-12-0{d}.xlsx" for d in range(1, 8)])
        # limite = 04/12: ficam 04 a 07
        self.assertEqual(self.apagados("r"), ["rel_2026-12-01.xlsx", "rel_2026-12-02.xlsx", "rel_2026-12-03.xlsx"])

    def test_mais_recente_fica_mesmo_antigo(self):
        self.criar("r", "rel_2026-10-01.xlsx", "rel_2026-10-02.xlsx")
        self.assertEqual(self.apagados("r"), ["rel_2026-10-01.xlsx"])

    def test_cada_tipo_tem_seu_mais_recente(self):
        # o PDF falhou nos últimos dias: o último PDF fica, mesmo fora da janela
        self.criar("c", "comp_2026-12_2026-12-06.xlsx", "comp_2026-12_2026-12-01.xlsx", "comp_2026-12_2026-12-01.pdf")
        self.assertEqual(self.apagados("c"), ["comp_2026-12_2026-12-01.xlsx"])

    def test_tipo_obsoleto_sai_inteiro(self):
        self.criar("t", "proposta_2026-12-07.xlsx", "separacao_2026-10-30.pdf", "separacao_2026-11-20.pdf")
        # separacao: último em 20/11, 17 dias antes da última rodada (07/12) -> fica só o mais recente
        self.assertEqual(self.apagados("t"), ["separacao_2026-10-30.pdf"])
        self.assertEqual(self.apagados("t", {**REGRA, "tipo_obsoleto_dias": 10}),
                         ["separacao_2026-10-30.pdf", "separacao_2026-11-20.pdf"])

    def test_fechamento_do_mes(self):
        self.criar("c", "comp_2026-10_2026-10-30.xlsx", "comp_2026-10_2026-10-31.xlsx",
                   "comp_2026-11_2026-11-29.xlsx", "comp_2026-11_2026-11-30.xlsx",
                   "comp_2026-12_2026-12-01.xlsx", "comp_2026-12_2026-12-06.xlsx")
        regra = {**REGRA, "manter_fechamento_mes": True, "tipo_obsoleto_dias": 400}
        self.assertEqual(self.apagados("c", regra),
                         ["comp_2026-10_2026-10-30.xlsx", "comp_2026-11_2026-11-29.xlsx",
                          "comp_2026-12_2026-12-01.xlsx"])

    def test_sem_fechamento_apaga_meses_anteriores(self):
        self.criar("c", "comp_2026-11_2026-11-30.xlsx", "comp_2026-12_2026-12-06.xlsx")
        self.assertEqual(self.apagados("c"), ["comp_2026-11_2026-11-30.xlsx"])

    def test_pasta_vazia_e_nome_fixo(self):
        self.criar("g", "01_ranking_produtos.xlsx", "ranking_produtos_2026-12-07.pdf")
        self.assertEqual(self.apagados("g"), [])


class TestLimpar(Base):
    def test_apaga_so_o_que_deve_e_respeita_subpasta(self):
        p = self.criar("relatorio_karamello", "relatorio_karamello_2026-11-30.xlsx",
                       "relatorio_karamello_2026-12-07.xlsx", "fixo.xlsx")
        (p / "parquet").mkdir()
        (p / "parquet" / "relatorio_karamello_2026-01-01.pdf").write_text("x")
        removidos, travados = L.limpar(self.cfg(), HOJE, gold=self.gold, logs=self.logs)
        self.assertEqual(removidos, {"relatorio_karamello": 1})
        self.assertEqual(travados, [])
        self.assertEqual(self.restantes("relatorio_karamello"), ["fixo.xlsx", "relatorio_karamello_2026-12-07.xlsx"])
        self.assertTrue((p / "parquet" / "relatorio_karamello_2026-01-01.pdf").exists())

    def test_simular_nao_apaga(self):
        self.criar("r", "rel_2026-11-01.xlsx", "rel_2026-12-07.xlsx")
        removidos, _ = L.limpar(self.cfg(), HOJE, simular=True, gold=self.gold, logs=self.logs)
        self.assertEqual(removidos, {"r": 1})
        self.assertEqual(self.restantes("r"), ["rel_2026-11-01.xlsx", "rel_2026-12-07.xlsx"])

    def test_regra_por_relatorio(self):
        self.criar("transferencias", *[f"p_2026-12-0{d}.xlsx" for d in range(1, 8)])
        self.criar("outro", *[f"p_2026-12-0{d}.xlsx" for d in range(1, 8)])
        L.limpar(self.cfg({"transferencias": {"manter_dias": 7}}), HOJE, gold=self.gold, logs=self.logs)
        self.assertEqual(len(self.restantes("transferencias")), 7)
        self.assertEqual(len(self.restantes("outro")), 4)

    def test_arquivo_travado_vira_alerta(self):
        self.criar("r", "rel_2026-11-01.xlsx", "rel_2026-11-02.xlsx", "rel_2026-12-07.xlsx")
        original = Path.unlink

        def unlink(self_, *a, **k):
            if self_.name == "rel_2026-11-01.xlsx":
                raise PermissionError("aberto")
            return original(self_, *a, **k)

        with mock.patch.object(Path, "unlink", unlink):
            removidos, travados = L.limpar(self.cfg(), HOJE, gold=self.gold, logs=self.logs)
        self.assertEqual(removidos, {"r": 1})
        self.assertEqual([f.name for f in travados], ["rel_2026-11-01.xlsx"])

    def test_logs(self):
        self.logs.mkdir()
        (self.logs / "detalhe").mkdir()
        for nome in ["pipeline_20261001_060000.log", "pipeline_20261201_060000.log", "outro.log"]:
            (self.logs / nome).write_text("x")
        for nome in ["pipeline_20261125_060000_detalhe.log", "pipeline_20261206_060000_detalhe.log"]:
            (self.logs / "detalhe" / nome).write_text("x")
        removidos, _ = L.limpar(self.cfg(), HOJE, gold=self.gold, logs=self.logs)
        self.assertEqual(removidos, {"logs": 2})
        self.assertEqual(sorted(f.name for f in self.logs.iterdir() if f.is_file()),
                         ["outro.log", "pipeline_20261201_060000.log"])
        self.assertEqual([f.name for f in (self.logs / "detalhe").iterdir()], ["pipeline_20261206_060000_detalhe.log"])


class TestConfig(Base):
    def test_config_do_repositorio(self):
        cfg = L.carregar_config(L.CONFIG)
        self.assertTrue(cfg["relatorios"]["comparativo_diario"]["manter_fechamento_mes"])
        self.assertEqual(cfg["relatorios"]["transferencias"]["manter_dias"], 7)
        self.assertEqual(L.regra_da_pasta(cfg, "qualquer")["manter_dias"], 3)

    def test_chave_desconhecida(self):
        arq = self.tmp / "r.yaml"
        arq.write_text("padrao: {manter_dia: 3}\n", encoding="utf-8")
        with self.assertRaises(L.ErroConfig):
            L.carregar_config(arq)

    def test_main_codigos(self):
        arq = self.tmp / "r.yaml"
        arq.write_text("padrao: {manter_dias: -1}\n", encoding="utf-8")
        self.assertEqual(L.main(["--config", str(arq), "--simular"]), 1)


if __name__ == "__main__":
    unittest.main()
