"""Caminhos do projeto, num lugar só. Todos os scripts usam estes, para rodar de qualquer pasta.

Camadas:
    data/raw       extração do Microvix (Parquet) e arquivos importados (data/raw/import)
    data/curated   fatos e dimensões (Parquet)
    data/gold      saídas para o negócio: uma pasta por relatório (Excel, PDF e, se houver, parquet/)

Os relatórios com data no nome (relatorio_AAAA-MM-DD.xlsx/.pdf) são limpos pelo limpar_saidas.py
(regras em retencao.yaml); os de nome fixo são sobrescritos a cada execução.
"""
from pathlib import Path

RAIZ = Path(__file__).resolve().parent
DATA = RAIZ / "data"
RAW = DATA / "raw"
CURATED = DATA / "curated"
GOLD = DATA / "gold"
REF = RAIZ / "ref"
LOGS = RAIZ / "logs"
CONFIG = RAIZ / "config.yaml"

# Pastas dos relatórios em data/gold (nome da pasta -> o que tem nela)
RELATORIOS = {
    "ranking_produtos": "gold.py: 01_ranking_produtos.xlsx e 01_ranking_produtos_lojas.xlsx (+ PDFs do pdf_relatorios.py)",
    "cobertura": "gold.py: 02_cobertura.xlsx (+ PDF do pdf_relatorios.py)",
    "vendas_tamanho_linha": "gold.py: 03_vendas_tamanho_linha.xlsx",
    "ameacas_ruptura": "gold.py: 04_ameacas_ruptura.xlsx",
    "valor_medio": "gold.py: 05_valor_medio.xlsx",
    "estoque_loja_colecao": "estoque_loja_colecao.py: 06_estoque_loja_colecao.xlsx",
    "relatorio_karamello": "relatorio_excel.py: relatorio_karamello_AAAA-MM-DD.xlsx",
    "validacao_estoque": "estoque_historico.py: validacao_saldo_estoque.xlsx (+ parquet/)",
    "ciclo_vida": "estoque_historico.py: ciclo_vida_*.xlsx e dicionario_ciclo_vida.xlsx (+ parquet/)",
    "evolucao_estoque": "estoque_historico.py: evolucao_estoque_semanal*.xlsx (+ parquet/)",
    "transferencias": "proposta_transferencia.py: proposta_transferencia_*.xlsx e PDFs",
    "comparativo_diario": "comparativo_diario.py: comparativo_diario[_lojas]_AAAA-MM_AAAA-MM-DD.xlsx/.pdf",
    "marketing_nube": "exportar_contatos_nube.py: contatos_nube_AAAA-MM-DD.csv e exclusoes_AAAA-MM-DD.xlsx",
    "performance_vendedoras": "performance_vendedoras.py: performance_vendedoras.xlsx",
    "crm": "crm_clientes.py: clientes_segmentos.parquet e crm_clientes.xlsx",
}


def pasta_relatorio(nome: str) -> Path:
    """data/gold/<nome>, criada se não existir. Só aceita os relatórios de RELATORIOS."""
    if nome not in RELATORIOS:
        raise ValueError(f"relatório desconhecido: {nome!r} (cadastre em caminhos.RELATORIOS)")
    pasta = GOLD / nome
    pasta.mkdir(parents=True, exist_ok=True)
    return pasta


def relativo(caminho: Path) -> str:
    """Caminho relativo à raiz do projeto, para mensagens de log mais curtas."""
    caminho = Path(caminho)
    try:
        return caminho.resolve().relative_to(RAIZ).as_posix()
    except ValueError:
        return str(caminho)
