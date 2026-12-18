"""Parâmetros do CRM, lidos do crm.yaml (versionado)."""
from dataclasses import dataclass, field
from pathlib import Path

import yaml

RAIZ = Path(__file__).resolve().parent.parent
ARQUIVO = RAIZ / "crm.yaml"


@dataclass
class Parametros:
    dias_nova: int = 60
    dias_ativa: int = 180
    dias_em_risco: int = 365
    dias_inativa: int = 730
    vip_pct: float = 0.10
    vip_janela_dias: int = 365
    revendedora_por_atacado_alterdata: bool = False
    alterdata_clientes: str = "data/raw/import/extracao_clientes.xlsx"
    alterdata_vendedores: str = "data/raw/import/extracao_vendedores.xlsx"
    emails_invalidos: list = field(default_factory=lambda: ["email@email.com"])
    dominios_invalidos: list = field(default_factory=list)
    pasta_saida: str = "data/gold/crm"
    carteira_janela_dias: int = 365
    carteira_dias_vendedora_ativa: int = 60
    carteira_min_cupons: int = 10
    carteira_usuarios_fora: list = field(default_factory=lambda: ["Sistema"])
    listas_dias_semana: int = 6
    listas_contatos_dia: int = 15
    listas_intervalo_dias: int = 14
    listas_pct_controle: float = 0.10
    listas_dias_novidade: int = 14
    listas_marcos_dias: list = field(default_factory=lambda: [120, 180])
    mensagens: dict = field(default_factory=dict)

    def caminho(self, rel: str) -> Path:
        p = Path(rel)
        return p if p.is_absolute() else RAIZ / p

    @property
    def saida(self) -> Path:
        return self.caminho(self.pasta_saida)

    def tabela(self) -> list[tuple[str, object]]:
        """Parâmetros de decisão, para a aba Notas."""
        return [("Nova: 1 compra, até (dias)", self.dias_nova),
                ("Ativa: última compra até (dias)", self.dias_ativa),
                ("Em risco: última compra até (dias)", self.dias_em_risco),
                ("Inativa: última compra até (dias); acima, Adormecida", self.dias_inativa),
                ("VIP: maior valor (fração das clientes)", self.vip_pct),
                ("VIP: janela de valor (dias)", self.vip_janela_dias),
                ("Carteira: janela para a vendedora que mais vendeu (dias)", self.carteira_janela_dias),
                ("Carteira: vendedora precisa ter vendido nos últimos (dias)", self.carteira_dias_vendedora_ativa),
                ("Carteira: mínimo de cupons nesse período", self.carteira_min_cupons),
                ("Carteira: usuários genéricos sem carteira", ", ".join(self.carteira_usuarios_fora)),
                ("Listas: dias de contato na semana (a partir de segunda)", self.listas_dias_semana),
                ("Listas: contatos por dia por vendedora", self.listas_contatos_dia),
                ("Listas: dias mínimos entre dois contatos", self.listas_intervalo_dias),
                ("Listas: grupo de controle (fração sorteada)", self.listas_pct_controle),
                ("Listas: peça nova = chegou na loja nos últimos (dias)", self.listas_dias_novidade),
                ("Listas: marcos de dias sem compra", ", ".join(map(str, self.listas_marcos_dias)))]


def carregar(caminho: Path = ARQUIVO) -> Parametros:
    dados = (yaml.safe_load(caminho.read_text(encoding="utf-8")) or {}) if caminho.is_file() else {}
    desconhecidos = set(dados) - set(Parametros.__dataclass_fields__)
    if desconhecidos:
        raise ValueError(f"{caminho.name}: chave(s) desconhecida(s): {', '.join(sorted(desconhecidos))}")
    p = Parametros(**dados)
    if not (0 < p.dias_nova <= p.dias_ativa < p.dias_em_risco < p.dias_inativa):
        raise ValueError("crm.yaml: os cortes precisam ser crescentes (nova <= ativa < em_risco < inativa)")
    if not 0 < p.vip_pct < 1:
        raise ValueError("crm.yaml: vip_pct entre 0 e 1 (ex.: 0.10)")
    from crm.listas import MOTIVOS
    faltam = set(MOTIVOS) - set(p.mensagens or {})
    if faltam:
        raise ValueError(f"crm.yaml: falta a mensagem de: {', '.join(sorted(faltam))}")
    if not 1 <= p.listas_dias_semana <= 7 or p.listas_contatos_dia < 1 or not 0 <= p.listas_pct_controle < 1:
        raise ValueError("crm.yaml: listas_dias_semana de 1 a 7, listas_contatos_dia >= 1, "
                         "listas_pct_controle entre 0 e 1")
    if p.carteira_janela_dias < 1 or p.carteira_dias_vendedora_ativa < 1 or p.carteira_min_cupons < 0:
        raise ValueError("crm.yaml: parâmetros de carteira precisam ser positivos")
    return p
