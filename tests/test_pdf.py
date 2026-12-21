"""Testes do PDF opcional dos relatórios (pdf_relatorios.py), do filtro de estoque da cobertura
e do top 20 mensal do ranking.

Rodar da raiz do repositório:
    python -m unittest discover -s tests -v

O teste de integração com o LibreOffice é ignorado automaticamente se ele não estiver instalado.
"""
import datetime as dt
import os
import hashlib
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import pdf_relatorios as P  # noqa: E402
from regras_cobertura import somente_com_estoque  # noqa: E402
from regras_ranking import periodo_mes, rotulo_mes, top_mensal, top_mensal_por_loja  # noqa: E402

CAB = ["Referência", "Produto", "Linha", "Estoque atual", "Peças vendidas (30 dias)", "Venda média/dia",
       "Cobertura (dias)", "Classificação", "Data de entrada no estoque", "Data da última venda",
       "Dias em estoque"]
AGORA = dt.datetime(2026, 11, 16, 14, 5)


def xlsx_cobertura(caminho: Path, estoques=(0, 5, -2, 1, 0, 12)) -> Path:
    """XLSX no mesmo layout do gold.py: nota, legenda, cabeçalho na linha 3, dados a partir da 4."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Cobertura"
    ws["A1"] = "Coleção TESTE · dados até 16/11/2026"
    ws["A2"] = "Data de entrada em amarelo = saldo da implantação"
    ws["A2"].fill = PatternFill("solid", fgColor="FFE699")
    for j, c in enumerate(CAB, start=1):
        cel = ws.cell(3, j, c)
        cel.font = Font(name="Arial", bold=True, color="FFFFFF")
        cel.fill = PatternFill("solid", fgColor="4A2C5E")
    for i, est in enumerate(estoques, start=4):
        ws.append([f"REF{i}", f"PRODUTO {i}", "CAMISA", est, 3, 0.1, 10.0, "Baixa",
                   dt.datetime(2026, 7, 1) if i % 3 == 0 else None, dt.datetime(2026, 11, 1),
                   138 if i % 3 == 0 else None])
        ws.cell(i, 9).fill = PatternFill("solid", fgColor="FFE699")
    ws.freeze_panes = "B4"
    ws.auto_filter.ref = f"A3:K{3 + len(estoques)}"
    resumo = wb.create_sheet("Resumo")
    resumo.append(["Classificação", "Referências"])
    wb.save(caminho)
    return caminho


CAB_RANKING = ["Rank", "Referência", "Produto", "Linha", "Peças vendidas", "Faturamento líquido (R$)",
               "Estoque atual"]


def xlsx_ranking(caminho: Path, n: int = 20) -> Path:
    """XLSX no layout do relatório 1 do gold.py: nota na linha 1, linha 2 vazia, cabeçalho na 3."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Ranking"
    ws["A1"] = "Coleção TESTE · top 20 por peças vendidas em novembro/2026 (01/11 a 15/11/2026)"
    for j, c in enumerate(CAB_RANKING, start=1):
        ws.cell(3, j, c)
    for i in range(1, n + 1):
        ws.append([i, f"REF{i}", f"PRODUTO {i}", "CAMISA", 100 - i, 1000.0 - i, 5])
    wb.save(caminho)
    return caminho


def cfg_cobertura(**extra) -> dict:
    base = {
        "arquivo": "02_cobertura.xlsx", "abas": ["Cobertura"], "titulo": "Karamello · Cobertura de Estoque",
        "nome_pdf": "cobertura_estoque", "filtros": [{"coluna": "Estoque atual", "operador": ">", "valor": 0}],
        "colunas": {"Referência": {"largura": 14, "quebrar_linha": True},
                    "Produto": {"largura": 36, "quebrar_linha": True}, "Linha": 20, "Estoque atual": 8,
                    "Peças vendidas (30 dias)": 11, "Venda média/dia": 9, "Cobertura (dias)": 10,
                    "Classificação": {"largura": 12, "alinhamento": "centro"},
                    "Data de entrada no estoque": 12, "Data da última venda": 12, "Dias em estoque": 9},
    }
    base.update(extra)
    return P.config_relatorio("cobertura", base)


def sha(caminho: Path) -> str:
    return hashlib.sha256(Path(caminho).read_bytes()).hexdigest()


class TmpTestCase(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()


class TestConfig(TmpTestCase):
    def test_arquivo_ausente_e_desligado(self):
        cfg = P.carregar_config(self.tmp / "nao_existe.yaml")
        self.assertFalse(cfg["ativo"])
        self.assertEqual(P.relatorios_a_gerar(cfg), [])

    def test_config_do_repositorio(self):
        cfg = P.carregar_config(P.CONFIG_PDF)
        self.assertTrue(cfg["ativo"])
        self.assertIsNone(cfg["pasta_saida"])      # PDF ao lado do XLSX, na pasta do relatório
        self.assertIn("cobertura", cfg["relatorios"])
        self.assertIn("ranking", cfg["relatorios"])

    def test_ranking_no_repositorio(self):
        r = P.carregar_config(P.CONFIG_PDF)["relatorios"]["ranking"]
        self.assertTrue(r["ativo"])
        self.assertEqual(r["arquivo"], "ranking_produtos/01_ranking_produtos.xlsx")
        self.assertEqual(r["abas"], ["Ranking"])
        self.assertEqual(r["nome_pdf"], "ranking_produtos")
        self.assertEqual(r["filtros"], [])
        # toda coluna do gold.py tem largura configurada (sem aviso de largura automática)
        self.assertEqual(set(r["colunas"]), set(CAB_RANKING))

    def test_chave_geral_desligada_ignora_relatorios(self):
        arq = self.tmp / "c.yaml"
        arq.write_text("ativo: false\nrelatorios:\n  cobertura: {arquivo: x.xlsx}\n", encoding="utf-8")
        self.assertEqual(P.relatorios_a_gerar(P.carregar_config(arq)), [])

    def test_relatorio_inativo(self):
        arq = self.tmp / "c.yaml"
        arq.write_text("ativo: true\nrelatorios:\n  cobertura: {ativo: false, arquivo: x.xlsx}\n"
                       "  outro: {arquivo: y.xlsx}\n", encoding="utf-8")
        self.assertEqual(P.relatorios_a_gerar(P.carregar_config(arq)), ["outro"])

    def test_chaves_ausentes_recebem_padrao(self):
        arq = self.tmp / "c.yaml"
        arq.write_text("ativo: true\nrelatorios:\n  cobertura: {arquivo: x.xlsx}\n", encoding="utf-8")
        cfg = P.carregar_config(arq)
        r = cfg["relatorios"]["cobertura"]
        self.assertIsNone(cfg["pasta_saida"])
        self.assertEqual(r["nome_pdf"], "cobertura")
        self.assertEqual(r["fonte_pt"], 10)
        self.assertEqual(r["bordas"], {"ativo": True, "estilo": "thin", "cor": "BFBFBF"})
        self.assertEqual(r["filtros"], [])

    def test_operador_invalido_e_arquivo_faltando(self):
        with self.assertRaises(P.ErroPDF):
            P.config_relatorio("x", {"arquivo": "a.xlsx", "filtros": [{"coluna": "c", "operador": "~", "valor": 0}]})
        with self.assertRaises(P.ErroPDF):
            P.config_relatorio("x", {"ativo": True})

    def test_so_relatorio_desconhecido(self):
        arq = self.tmp / "c.yaml"
        arq.write_text("ativo: true\nrelatorios:\n  cobertura: {arquivo: x.xlsx}\n", encoding="utf-8")
        with self.assertRaises(P.ErroPDF):
            P.relatorios_a_gerar(P.carregar_config(arq), ["vendas"])

    def test_main_desligado_nao_chama_libreoffice(self):
        arq = self.tmp / "c.yaml"
        arq.write_text("ativo: false\npasta_saida: " + str(self.tmp / "pdf").replace("\\", "/") + "\n",
                       encoding="utf-8")
        with mock.patch.object(P, "localizar_soffice") as loc, mock.patch.object(P.subprocess, "run") as run:
            self.assertEqual(P.main(["--config", str(arq)]), 0)
        loc.assert_not_called()
        run.assert_not_called()
        self.assertFalse((self.tmp / "pdf").exists())


class TestNome(unittest.TestCase):
    def test_nome_com_data(self):
        self.assertEqual(P.nome_arquivo_pdf("cobertura_estoque", dt.date(2026, 11, 16)),
                         "cobertura_estoque_2026-11-16.pdf")


class TestFiltro(TmpTestCase):
    def _ws(self, estoques):
        wb = load_workbook(xlsx_cobertura(self.tmp / "a.xlsx", estoques))
        return wb["Cobertura"]

    def _estoques(self, ws):
        return [ws.cell(i, 4).value for i in range(4, ws.max_row + 1)]

    def test_remove_zero_e_negativo_mantem_um(self):
        ws = self._ws((0, 5, -2, 1, 0, 12))
        removidas = P.aplicar_filtros(ws, [{"coluna": "Estoque atual", "operador": ">", "valor": 0}])
        self.assertEqual(removidas, 3)
        self.assertEqual(self._estoques(ws), [5, 1, 12])
        self.assertEqual([ws.cell(i, 1).value for i in range(4, 7)], ["REF5", "REF7", "REF9"])

    def test_idempotente(self):
        ws = self._ws((0, 5, -2, 1, 0, 12))
        f = [{"coluna": "Estoque atual", "operador": ">", "valor": 0}]
        P.aplicar_filtros(ws, f)
        antes = [[c.value for c in r] for r in ws.iter_rows()]
        self.assertEqual(P.aplicar_filtros(ws, f), 0)
        self.assertEqual([[c.value for c in r] for r in ws.iter_rows()], antes)

    def test_operadores(self):
        casos = {">": [3], ">=": [1, 3], "<": [-1], "<=": [-1, 1], "==": [1], "!=": [-1, 3]}
        for op, esperado in casos.items():
            with self.subTest(op=op):
                ws = self._ws((-1, 1, 3))
                P.aplicar_filtros(ws, [{"coluna": "Estoque atual", "operador": op, "valor": 1}])
                self.assertEqual(self._estoques(ws), esperado)

    def test_valor_vazio_nao_atende(self):
        ws = self._ws((None, 2))
        P.aplicar_filtros(ws, [{"coluna": "Estoque atual", "operador": ">", "valor": 0}])
        self.assertEqual(self._estoques(ws), [2])

    def test_coluna_inexistente(self):
        ws = self._ws((1,))
        with self.assertRaisesRegex(P.ErroPDF, "Estoque total"):
            P.aplicar_filtros(ws, [{"coluna": "Estoque total", "operador": ">", "valor": 0}])


class TestPreparacao(TmpTestCase):
    def preparar(self, estoques=(0, 5, -2, 1, 0, 12), **extra):
        origem = xlsx_cobertura(self.tmp / "02_cobertura.xlsx", estoques)
        hash_antes = sha(origem)
        copia = self.tmp / "copia.xlsx"
        avisos = []
        n = P.preparar_copia(origem, copia, cfg_cobertura(**extra), AGORA, avisos)
        self.assertEqual(sha(origem), hash_antes, "o XLSX original foi alterado")
        return n, load_workbook(copia), avisos, origem

    def test_pagina_e_abas(self):
        n, wb, _, _ = self.preparar()
        self.assertEqual(n, 3)
        self.assertEqual(wb.sheetnames, ["Cobertura"])
        ws = wb["Cobertura"]
        self.assertEqual(ws.page_setup.orientation, "landscape")
        self.assertEqual(str(ws.page_setup.paperSize), str(ws.PAPERSIZE_A4))
        self.assertTrue(ws.sheet_properties.pageSetUpPr.fitToPage)
        self.assertEqual(ws.page_setup.fitToWidth, 1)
        self.assertEqual(ws.page_setup.fitToHeight, 0)
        self.assertEqual(ws.print_title_rows, "$1:$3")
        self.assertIsNone(ws.auto_filter.ref)
        self.assertIsNone(ws.freeze_panes)
        self.assertAlmostEqual(ws.page_margins.left, 0.4)
        self.assertAlmostEqual(ws.page_margins.top, 0.8)

    def test_cabecalho_rodape(self):
        _, wb, _, _ = self.preparar()
        ws = wb["Cobertura"]
        self.assertEqual(ws.oddHeader.left.text, "Karamello · Cobertura de Estoque")
        self.assertEqual(ws.oddHeader.right.text, "Gerado em 16/11/2026 14:05")
        self.assertEqual(ws.oddFooter.center.text, "Página &P de &N")

    def test_larguras_alinhamento_cores(self):
        _, wb, _, _ = self.preparar()
        ws = wb["Cobertura"]
        larg = {c: ws.column_dimensions[c].width for c in "ABCDEFGHIJK"}
        self.assertEqual(larg, {"A": 14, "B": 36, "C": 20, "D": 8, "E": 11, "F": 9, "G": 10, "H": 12,
                                "I": 12, "J": 12, "K": 9})
        self.assertEqual(sum(larg.values()), 153)
        self.assertTrue(ws["A4"].alignment.wrap_text and ws["B4"].alignment.wrap_text)
        self.assertEqual((ws["A4"].alignment.horizontal, ws["A4"].alignment.indent), ("left", 1))
        self.assertEqual(ws["D4"].alignment.horizontal, "right")
        self.assertEqual(ws["H4"].alignment.horizontal, "center")
        self.assertEqual(ws["J4"].alignment.horizontal, "center")
        self.assertTrue(ws["A3"].alignment.wrap_text)
        self.assertEqual(ws.row_dimensions[3].height, 40)
        self.assertEqual(ws["A3"].fill.fgColor.rgb[-6:], "4A2C5E")
        self.assertEqual(ws["A3"].font.color.rgb[-6:], "FFFFFF")
        self.assertTrue(ws["A3"].font.b)
        self.assertEqual(ws["I4"].fill.fgColor.rgb[-6:], "FFE699")
        self.assertEqual((ws["D4"].font.name, ws["D4"].font.sz), ("Arial", 10))
        self.assertEqual(ws["A2"].font.sz, 9)

    def test_bordas_apos_filtro(self):
        _, wb, _, _ = self.preparar()
        ws = wb["Cobertura"]
        ultima = 6                                   # 3 linhas de dados depois do filtro
        for i in range(3, ultima + 1):
            for j in range(1, 12):
                b = ws.cell(i, j).border
                for lado in (b.left, b.right, b.top, b.bottom):
                    self.assertEqual(lado.style, "thin", f"célula {i},{j}")
                    self.assertEqual(lado.color.rgb[-6:], "BFBFBF")
        self.assertIsNone(ws["I5"].value)            # célula vazia também tem borda
        for cel in ("A1", "A2", "B1", "A7", "L4"):
            self.assertIsNone(ws[cel].border.left.style, cel)

    def test_bordas_desligadas(self):
        _, wb, _, origem = self.preparar(bordas={"ativo": False})
        ws = wb["Cobertura"]
        self.assertIsNone(ws["A3"].border.left.style)
        self.assertIsNone(ws["D4"].border.left.style)
        self.assertIsNone(load_workbook(origem)["Cobertura"]["D4"].border.left.style)

    def test_coluna_sem_largura_gera_aviso(self):
        colunas = cfg_cobertura()["colunas"]
        colunas = {k: v for k, v in colunas.items() if k != "Peças vendidas (30 dias)"}
        _, wb, avisos, _ = self.preparar(colunas=colunas)
        self.assertTrue(any("Peças vendidas (30 dias)" in a for a in avisos))
        self.assertLessEqual(wb["Cobertura"].column_dimensions["E"].width, 45)

    def test_aba_inexistente(self):
        with self.assertRaises(P.ErroPDF):
            self.preparar(abas=["Cobertura", "Nao existe"])

    def test_tabela_vazia_nao_gera_pdf(self):
        origem = xlsx_cobertura(self.tmp / "02_cobertura.xlsx", (0, -1, 0))
        with mock.patch.object(P, "converter_pdf") as conv:
            r = P.gerar_relatorio("cobertura", cfg_cobertura(), self.tmp / "pdf", Path("soffice"),
                                  AGORA, self.tmp)
        self.assertIsNone(r)
        conv.assert_not_called()
        self.assertFalse((self.tmp / "pdf").exists())
        self.assertTrue(origem.exists())


class TestGeracaoMock(TmpTestCase):
    """Fluxo completo com a conversão simulada: nome, sobrescrita no mesmo dia, original intacto."""

    def _falso_converter(self, soffice, xlsx, pasta, timeout=0):
        pdf = pasta / (xlsx.stem + ".pdf")
        pdf.write_bytes(b"%PDF-1.7 teste " + str(dt.datetime.now().timestamp()).encode())
        return pdf

    def test_nome_sobrescrita_e_original_intacto(self):
        origem = xlsx_cobertura(self.tmp / "02_cobertura.xlsx")
        h = sha(origem)
        saida = self.tmp / "pdf"
        with mock.patch.object(P, "converter_pdf", side_effect=self._falso_converter):
            p1 = P.gerar_relatorio("cobertura", cfg_cobertura(), saida, Path("soffice"), AGORA, self.tmp)
            c1 = p1.read_bytes()
            p2 = P.gerar_relatorio("cobertura", cfg_cobertura(), saida, Path("soffice"),
                                   AGORA.replace(hour=18), self.tmp)
            p3 = P.gerar_relatorio("cobertura", cfg_cobertura(), saida, Path("soffice"),
                                   AGORA + dt.timedelta(days=1), self.tmp)
        self.assertEqual(p1.name, "cobertura_estoque_2026-11-16.pdf")
        self.assertEqual(p1, p2)
        self.assertNotEqual(c1, p2.read_bytes())
        self.assertEqual(p3.name, "cobertura_estoque_2026-11-17.pdf")
        self.assertEqual(sorted(f.name for f in saida.iterdir()),
                         ["cobertura_estoque_2026-11-16.pdf", "cobertura_estoque_2026-11-17.pdf"])
        self.assertEqual(sha(origem), h)

    def test_converte_ranking_de_verdade(self):
        (self.tmp / "ranking_produtos").mkdir()
        xlsx_ranking(self.tmp / "ranking_produtos" / "01_ranking_produtos.xlsx")
        cfg = P.carregar_config(P.CONFIG_PDF)["relatorios"]["ranking"]
        pdf = P.gerar_relatorio("ranking", cfg, self.tmp / "pdf", None, AGORA, self.tmp)
        self.assertEqual(pdf.name, "ranking_produtos_2026-11-16.pdf")
        self.assertEqual(pdf.read_bytes()[:4], b"%PDF")

    def test_origem_inexistente(self):
        with self.assertRaisesRegex(P.ErroPDF, "não encontrado"):
            P.gerar_relatorio("cobertura", cfg_cobertura(), self.tmp / "pdf", Path("soffice"), AGORA, self.tmp)

    def test_pdf_aberto_vira_dica(self):
        pdf = self.tmp / "x.pdf"
        pdf.write_bytes(b"%PDF")
        with mock.patch.object(P.os, "replace", side_effect=PermissionError("travado")):
            with self.assertRaisesRegex(P.ErroPDF, "Feche o PDF"):
                P.publicar(pdf, self.tmp / "pdf" / "y.pdf")
        self.assertFalse((self.tmp / "pdf" / "y.pdf.tmp").exists())

    def test_converter_sem_pdf_gera_erro(self):
        xlsx = xlsx_cobertura(self.tmp / "a.xlsx")
        falso = mock.Mock(returncode=1, stderr="falhou", stdout="")
        with mock.patch.object(P.subprocess, "run", return_value=falso):
            with self.assertRaisesRegex(P.ErroPDF, "não gerou o PDF"):
                P.converter_pdf(Path("soffice"), xlsx, self.tmp)


class TestSoffice(TmpTestCase):
    def test_config_local_tem_prioridade(self):
        exe = self.tmp / "soffice.exe"
        exe.write_text("")
        cfg = self.tmp / "config.yaml"
        cfg.write_text(f"soffice: '{exe}'\n", encoding="utf-8")
        with mock.patch.object(P.shutil, "which", return_value="C:/outro/soffice.exe"):
            self.assertEqual(P.localizar_soffice(cfg), exe)

    def test_config_local_invalido(self):
        cfg = self.tmp / "config.yaml"
        cfg.write_text("soffice: 'C:/nao/existe/soffice.exe'\n", encoding="utf-8")
        with self.assertRaisesRegex(P.ErroPDF, "não existe"):
            P.localizar_soffice(cfg)

    def test_path(self):
        with mock.patch.object(P.shutil, "which", return_value="C:/lo/soffice.exe"):
            self.assertEqual(P.localizar_soffice(self.tmp / "sem.yaml"), Path("C:/lo/soffice.exe"))

    def test_nao_encontrado(self):
        with mock.patch.object(P.shutil, "which", return_value=None), \
                mock.patch.object(P, "CAMINHOS_SOFFICE", [self.tmp / "nada.exe"]):
            with self.assertRaisesRegex(P.ErroPDF, "não encontrado"):
                P.localizar_soffice(self.tmp / "sem.yaml")

    def test_caminho_padrao_quando_fora_do_path(self):
        # PATH reduzido (Agendador, lançador): acha pelo caminho padrão do sistema
        exe = self.tmp / "soffice"
        exe.write_text("")
        with mock.patch.object(P.shutil, "which", return_value=None), \
                mock.patch.object(P, "CAMINHOS_SOFFICE", [self.tmp / "nada.exe", exe]):
            self.assertEqual(P.localizar_soffice(self.tmp / "sem.yaml"), exe)

    @unittest.skipIf(os.name == "nt", "PATH do sistema só é completado fora do Windows")
    def test_ambiente_completa_path_reduzido(self):
        with mock.patch.dict(P.os.environ, {"PATH": "/nao_existe"}):
            dirs = P.ambiente_soffice()["PATH"].split(os.pathsep)
        self.assertEqual(dirs[0], "/nao_existe")
        self.assertIn("/usr/bin", dirs)
        self.assertIn("/bin", dirs)

    def test_caminhos_padrao_incluem_linux(self):
        self.assertIn(Path("/usr/bin/soffice"), P.CAMINHOS_SOFFICE)
        self.assertIn(Path("/usr/lib/libreoffice/program/soffice"), P.CAMINHOS_SOFFICE)


class TestFiltroGold(unittest.TestCase):
    def test_somente_com_estoque(self):
        df = pd.DataFrame({"estoque": [0, 3, -1, 1, None], "impl": [True, False, True, True, False]})
        out, removidas = somente_com_estoque(df)
        self.assertEqual(removidas, 3)
        self.assertEqual(out["estoque"].tolist(), [3, 1])
        self.assertEqual(out["impl"].tolist(), [False, True])     # destaque segue a mesma linha
        self.assertEqual(out.index.tolist(), [0, 1])               # índice refeito (alinhamento por posição)


class TestRankingGold(unittest.TestCase):
    def test_periodo_e_rotulo(self):
        self.assertEqual(periodo_mes(dt.date(2026, 11, 15)), (dt.date(2026, 11, 1), dt.date(2026, 11, 15)))
        self.assertEqual(periodo_mes(dt.date(2026, 12, 1)), (dt.date(2026, 12, 1), dt.date(2026, 12, 1)))
        self.assertEqual(rotulo_mes(dt.date(2026, 3, 9)), "março/2026")

    def test_top_n_por_quantidade(self):
        df = pd.DataFrame({"referencia": [f"R{i:02d}" for i in range(30)],
                           "pecas": list(range(30)), "faturamento": [1.0] * 30})
        out = top_mensal(df)
        self.assertEqual(len(out), 20)
        self.assertEqual(out["rank"].tolist(), list(range(1, 21)))
        self.assertEqual(out["pecas"].tolist(), list(range(29, 9, -1)))

    def test_empate_e_sem_venda(self):
        df = pd.DataFrame({"referencia": ["B", "A", "C", "D", "E"],
                           "pecas": [5, 5, 5, 0, -1], "faturamento": [10.0, 10.0, 50.0, 0.0, -5.0]})
        out = top_mensal(df, n=2)
        self.assertEqual(out["referencia"].tolist(), ["C", "A"])      # faturamento, depois referência
        self.assertEqual(top_mensal(df)["referencia"].tolist(), ["C", "A", "B"])   # zero/negativo saem


class TestLayoutRanking(TmpTestCase):
    def test_ranking_sem_avisos(self):
        origem = xlsx_ranking(self.tmp / "01_ranking_produtos.xlsx")
        cfg = P.carregar_config(P.CONFIG_PDF)["relatorios"]["ranking"]
        avisos = []
        n = P.preparar_copia(origem, self.tmp / "copia.xlsx", cfg, AGORA, avisos)
        self.assertEqual(n, 20)
        self.assertEqual(avisos, [])
        ws = load_workbook(self.tmp / "copia.xlsx")["Ranking"]
        self.assertEqual(ws.print_title_rows, "$1:$3")
        self.assertEqual(ws.cell(4, 1).alignment.horizontal, "center")


class TestRankingPorLoja(TmpTestCase):
    def test_top_por_loja(self):
        df = pd.DataFrame({
            "loja": ["2 - B"] * 3 + ["1 - A"] * 25 + ["3 - C"],
            "codigo_loja": [2] * 3 + [1] * 25 + [3],
            "referencia": ["X", "Y", "Z"] + [f"R{i:02d}" for i in range(25)] + ["W"],
            "pecas": [1, 3, 2] + list(range(25)) + [0],
            "faturamento": [1.0] * 29})
        out = top_mensal_por_loja(df, ordem_loja="codigo_loja")
        self.assertEqual(out["loja"].drop_duplicates().tolist(), ["1 - A", "2 - B"])   # C sem venda sai
        a = out[out["loja"] == "1 - A"]
        self.assertEqual(len(a), 20)                                    # top 20 dentro da loja
        self.assertEqual(a["rank"].tolist(), list(range(1, 21)))
        b = out[out["loja"] == "2 - B"]
        self.assertEqual(b["referencia"].tolist(), ["Y", "Z", "X"])
        self.assertEqual(b["rank"].tolist(), [1, 2, 3])                 # rank recomeça em cada loja

    def test_sem_venda_nenhuma(self):
        df = pd.DataFrame({"loja": ["A"], "referencia": ["X"], "pecas": [0], "faturamento": [0.0]})
        self.assertEqual(len(top_mensal_por_loja(df)), 0)

    def _xlsx(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "Ranking por loja"
        ws["A1"] = "Coleção TESTE · top 20 em cada loja"
        cab = ["Loja"] + CAB_RANKING[:-1] + ["Estoque atual na loja"]
        for j, c in enumerate(cab, start=1):
            ws.cell(3, j, c)
        for loja in ["1 - A", "2 - B", "3 - C"]:
            for i in range(1, 4):
                ws.append([loja, i, f"REF{i}", f"PRODUTO {i}", "CAMISA", 10 - i, 100.0, 2])
        wb.save(self.tmp / "01_ranking_produtos_lojas.xlsx")
        return self.tmp / "01_ranking_produtos_lojas.xlsx"

    def test_uma_loja_por_pagina_sem_avisos(self):
        cfg = P.carregar_config(P.CONFIG_PDF)["relatorios"]["ranking_lojas"]
        self.assertEqual(cfg["arquivo"], "ranking_produtos/01_ranking_produtos_lojas.xlsx")
        avisos = []
        n = P.preparar_copia(self._xlsx(), self.tmp / "copia.xlsx", cfg, AGORA, avisos)
        self.assertEqual(n, 9)
        self.assertEqual(avisos, [])
        ws = load_workbook(self.tmp / "copia.xlsx")["Ranking por loja"]
        self.assertEqual([b.id for b in ws.row_breaks.brk], [6, 9])     # depois da última linha de A e de B

    def test_coluna_da_quebra_inexistente(self):
        cfg = {**P.carregar_config(P.CONFIG_PDF)["relatorios"]["ranking_lojas"], "quebra_pagina_por": "Nada"}
        with self.assertRaises(P.ErroPDF):
            P.preparar_copia(self._xlsx(), self.tmp / "copia.xlsx", cfg, AGORA, [])


def _soffice_ou_none():
    try:
        return P.localizar_soffice()
    except P.ErroPDF:
        return None


@unittest.skipIf(_soffice_ou_none() is None, "LibreOffice não instalado")
class TestIntegracaoLibreOffice(TmpTestCase):
    def test_converte_de_verdade(self):
        origem = xlsx_cobertura(self.tmp / "02_cobertura.xlsx")
        h = sha(origem)
        pdf = P.gerar_relatorio("cobertura", cfg_cobertura(), self.tmp / "pdf", None, AGORA, self.tmp)
        self.assertEqual(pdf.read_bytes()[:4], b"%PDF")
        self.assertEqual(sha(origem), h)


if __name__ == "__main__":
    unittest.main()
