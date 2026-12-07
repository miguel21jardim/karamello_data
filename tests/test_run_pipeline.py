"""Testes do orquestrador (run_pipeline.py) com etapas falsas. Rodar: python -m unittest tests.test_run_pipeline -v"""
import json
import os
import sys
import tempfile
import textwrap
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import run_pipeline as RP  # noqa: E402
from run_pipeline import ALERTA, FALHA, OK, PULADA, Etapa, Opcoes  # noqa: E402


class Base(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp = Path(self._tmp.name)
        self.log = RP.Log(self.tmp / "logs" / "pipeline_x.log", self.tmp / "logs" / "detalhe" / "pipeline_x_detalhe.log")
        self._stdout = sys.stdout
        sys.stdout = open(os.devnull, "w")       # o Log também escreve no console

    def tearDown(self):
        sys.stdout.close()
        sys.stdout = self._stdout
        self.log.fechar()
        self._tmp.cleanup()

    def script(self, nome: str, corpo: str) -> str:
        (self.tmp / nome).write_text(textwrap.dedent(corpo), encoding="utf-8")
        return nome

    def rodar(self, etapas, opcoes=None):
        return {r.etapa: r for r in RP.executar(etapas, opcoes or Opcoes(), self.log, cwd=self.tmp)}

    def principal(self) -> str:
        return self.log.caminho.read_text(encoding="utf-8")

    def detalhe(self) -> str:
        return self.log.caminho_detalhe.read_text(encoding="utf-8")


class TestExecucao(Base):
    def test_status_por_codigo_de_saida(self):
        ok = self.script("ok.py", "print('gravado: x'); print('AVISO: algo')")
        alerta = self.script("alerta.py", "import sys; print('ALERTA: PDF não gerado'); sys.exit(3)")
        falha = self.script("falha.py", "raise ValueError('quebrou')")
        r = self.rodar([Etapa("a", ok), Etapa("b", alerta), Etapa("c", falha)])
        self.assertEqual((r["a"].status, r["a"].obs), (OK, "1 aviso(s)"))
        self.assertEqual((r["b"].status, r["b"].obs), (ALERTA, "PDF não gerado"))
        self.assertEqual((r["c"].status, r["c"].obs), (FALHA, "ValueError: quebrou"))

    def test_dependencia_que_falhou_pula_a_etapa(self):
        falha = self.script("falha.py", "import sys; sys.exit(1)")
        ok = self.script("ok.py", "print('ok')")
        r = self.rodar([Etapa("gold", falha), Etapa("pdf", ok, depende_de=("gold",)),
                        Etapa("outra", ok), Etapa("depois", ok, depende_de=("pdf",))])
        self.assertEqual(r["pdf"].status, PULADA)
        self.assertIn("gold", r["pdf"].obs)
        self.assertEqual(r["outra"].status, OK)
        self.assertEqual(r["depois"].status, PULADA)     # cadeia: a dependência foi pulada

    def test_alerta_conta_como_dependencia_atendida(self):
        alerta = self.script("alerta.py", "import sys; sys.exit(3)")
        ok = self.script("ok.py", "print('ok')")
        r = self.rodar([Etapa("estoque", alerta), Etapa("transf", ok, depende_de=("estoque",))])
        self.assertEqual(r["transf"].status, OK)

    def test_dependencia_fora_da_selecao_conta_como_atendida(self):
        ok = self.script("ok.py", "print('ok')")
        r = self.rodar([Etapa("pdf", ok, depende_de=("gold",))])
        self.assertEqual(r["pdf"].status, OK)

    def test_falha_critica_interrompe_mas_limpeza_roda(self):
        falha = self.script("falha.py", "import sys; sys.exit(1)")
        ok = self.script("ok.py", "print('ok')")
        r = self.rodar([Etapa("extract", falha, critica=True), Etapa("independente", ok),
                        Etapa("limpeza", ok, sempre=True)])
        self.assertEqual(r["independente"].status, PULADA)
        self.assertIn("interrompido", r["independente"].obs)
        self.assertEqual(r["limpeza"].status, OK)

    def test_tempo_esgotado(self):
        lento = self.script("lento.py", "import time; print('começou', flush=True); time.sleep(30)")
        r = self.rodar([Etapa("lenta", lento, timeout_min=0.02)])
        self.assertEqual(r["lenta"].status, FALHA)
        self.assertIn("tempo esgotado", r["lenta"].obs)

    def test_traceback_so_no_detalhe(self):
        falha = self.script("falha.py", """
            def f():
                raise RuntimeError("LibreOffice não encontrado")
            print("antes")
            f()
        """)
        self.rodar([Etapa("x", falha)])
        principal, detalhe = self.principal(), self.detalhe()
        self.assertIn("RuntimeError: LibreOffice não encontrado", principal)
        self.assertNotIn("Traceback", principal)
        self.assertNotIn('File "', principal)
        self.assertIn("Traceback", detalhe)
        self.assertIn("traceback completo em logs/detalhe/", principal)

    def test_so_pdf_sem_pdf(self):
        ok = self.script("ok.py", "print('ok')")
        r = self.rodar([Etapa("pdf", ok, so_pdf=True)], Opcoes(sem_pdf=True))
        self.assertEqual(r["pdf"].status, PULADA)
        r = self.rodar([Etapa("pdf", ok, so_pdf=True)], Opcoes(sem_pdf=True, motivo_sem_pdf="LibreOffice não encontrado"))
        self.assertEqual(r["pdf"].status, ALERTA)

    def test_gera_pdf_sem_libreoffice_vira_alerta(self):
        eco = self.script("eco.py", "import sys; print(' '.join(sys.argv[1:]))")
        r = self.rodar([Etapa("comp", eco, gera_pdf=True)], Opcoes(sem_pdf=True, motivo_sem_pdf="LibreOffice não encontrado"))
        self.assertEqual(r["comp"].status, ALERTA)
        self.assertIn("--sem-pdf", self.detalhe())

    def test_detalhe_vai_por_variavel_de_ambiente(self):
        eco = self.script("eco.py", "import os; print('detalhe=' + os.environ['KARAMELLO_DETALHE'])")
        self.rodar([Etapa("x", eco)], Opcoes(detalhe=True))
        self.assertIn("detalhe=1", self.principal())


class TestResumo(Base):
    def codigo(self, *status):
        return RP.resumo([RP.Resultado(f"e{i}", s, 1.0) for i, s in enumerate(status)], self.log, 0.1)

    def test_codigos(self):
        self.assertEqual(self.codigo(OK, OK), 0)
        self.assertEqual(self.codigo(OK, PULADA), 0)
        self.assertEqual(self.codigo(OK, ALERTA), 3)
        self.assertEqual(self.codigo(ALERTA, FALHA), 1)
        self.assertIn("Resumo:", self.principal())


class TestOpcoes(unittest.TestCase):
    def test_selecao(self):
        self.assertEqual([e.nome for e in RP.selecionar(None, None)], RP.NOMES)
        self.assertEqual([e.nome for e in RP.selecionar("pdf", None)], ["pdf", "limpeza"])
        self.assertEqual([e.nome for e in RP.selecionar(None, ["pdf", "gold"])], ["gold", "pdf"])

    def test_comando(self):
        e = {x.nome: x for x in RP.ETAPAS}
        op = Opcoes(sem_pdf=True, colecao="VERAO 26")
        self.assertEqual(RP.comando(e["comparativo"], op)[2:], ["comparativo_diario.py", "--sem-pdf"])
        self.assertEqual(RP.comando(e["gold"], op)[2:], ["gold.py", "--colecao", "VERAO 26"])
        self.assertEqual(RP.comando(e["extract"], op)[2:], ["extract.py", "tudo"])

    def test_dependencias_existem_e_vem_antes(self):
        vistos = set()
        for e in RP.ETAPAS:
            self.assertTrue(set(e.depende_de) <= vistos, e.nome)
            vistos.add(e.nome)
        self.assertTrue((Path(RP.RAIZ) / RP.ETAPAS[0].script).is_file())
        for e in RP.ETAPAS:
            self.assertTrue((RP.RAIZ / e.script).is_file(), e.script)


class TestLock(Base):
    def test_pega_e_recusa_com_processo_vivo(self):
        lock = self.tmp / "pipeline.lock"
        self.assertTrue(RP.pegar_lock(self.log, lock))
        self.assertEqual(json.loads(lock.read_text())["pid"], os.getpid())
        self.assertFalse(RP.pegar_lock(self.log, lock))      # o pid (este processo) está vivo

    def test_processo_morto_libera(self):
        lock = self.tmp / "pipeline.lock"
        lock.write_text(json.dumps({"pid": 99999999, "inicio": "ontem"}))
        self.assertTrue(RP.pegar_lock(self.log, lock))
        self.assertIn("não está mais rodando", self.principal())

    def test_lock_no_formato_antigo(self):
        lock = self.tmp / "pipeline.lock"
        lock.write_text("pid 123 desde 2026-12-01 06:00:00")
        self.assertTrue(RP.pegar_lock(self.log, lock))


if __name__ == "__main__":
    unittest.main()
