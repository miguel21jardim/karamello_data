"""Parâmetros da proposta de transferência, lidos do transferencias.yaml (versionado)."""
from dataclasses import dataclass, field
from pathlib import Path

import yaml

RAIZ = Path(__file__).resolve().parent.parent
CURATED = RAIZ / "data" / "curated"
ARQUIVO = RAIZ / "transferencias.yaml"


@dataclass
class Parametros:
    janela_venda_dias: int = 30
    diferenca_minima: int = 2
    dias_peca_nova: int = 7
    dias_transito: int = 7
    dias_recem_recebida: int = 14
    dias_anti_vai_e_volta: int = 30
    anti_vai_e_volta_escopo: str = "loja"
    matriz_sobre_estoque_real: bool = False
    pasta_saida: str = "data/gold/transferencias"
    pdf: dict = field(default_factory=lambda: {"ativo": True})
    conferencia: dict = field(default_factory=dict)

    @property
    def saida(self) -> Path:
        p = Path(self.pasta_saida)
        return p if p.is_absolute() else RAIZ / p

    def tabela(self) -> list[tuple[str, object]]:
        """Parâmetros de decisão, para a aba Notas."""
        return [("Janela de venda (dias)", self.janela_venda_dias),
                ("Diferença mínima O − D para mover entre lojas (peças)", self.diferenca_minima),
                ("Peça nova (dias desde a 1ª entrada na rede)", self.dias_peca_nova),
                ("Trânsito (dias)", self.dias_transito),
                ("Recém-recebida (dias)", self.dias_recem_recebida),
                ("Anti vai-e-volta (dias)", self.dias_anti_vai_e_volta),
                ("Anti vai-e-volta: escopo", self.anti_vai_e_volta_escopo),
                ("Matriz → Lojas sobre o estoque real (sem o Loja → Loja)",
                 "Sim" if self.matriz_sobre_estoque_real else "Não")]


def carregar(caminho: Path = ARQUIVO) -> Parametros:
    dados = (yaml.safe_load(caminho.read_text(encoding="utf-8")) or {}) if caminho.is_file() else {}
    validos = set(Parametros.__dataclass_fields__)
    desconhecidos = set(dados) - validos
    if desconhecidos:
        raise ValueError(f"{caminho.name}: chave(s) desconhecida(s): {', '.join(sorted(desconhecidos))}")
    p = Parametros(**dados)
    if p.anti_vai_e_volta_escopo not in ("par", "loja"):
        raise ValueError("anti_vai_e_volta_escopo: use 'par' ou 'loja'")
    if p.diferenca_minima < 2:
        raise ValueError("diferenca_minima: use 2 ou mais (com 1, a metade arredondada para baixo é 0)")
    return p
