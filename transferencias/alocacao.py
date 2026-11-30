"""Distribuição (Anexo C, R1 a R5 e R8): quem cede, quem recebe, quanto e quais cores/tamanhos.

Para cada referência (na ordem do ranking de produtos):
  - receptoras da posição mais alta para a mais baixa do ranking de lojas (empate: menor Cobertura) (R2);
  - cada uma recebe das doadoras na ordem R1: Matriz, depois peça parada (da loja mais baixa para a mais
    alta), depois excesso (idem), até a necessidade (Cobertura alvo) ou o fim da oferta (R3);
  - R4: doadora acima da receptora no ranking só cede peça parada, e só se a receptora vende a referência;
  - R5: não devolve a referência para quem a enviou no período (anti vai-e-volta).
Cor e tamanho: peça a peça, primeiro o SKU que a receptora não tem, depois o que ela tem menos; empate pelo
SKU mais vendido na rede na janela, depois o que a doadora tem mais.
"""
from dataclasses import dataclass, field

import pandas as pd

from . import regras as R
from .config import Parametros

ORDEM_DOADORA = {R.CENTRAL: 0, R.PARADA: 1, R.EXCESSO: 2}


@dataclass
class Resultado:
    linhas: pd.DataFrame                 # referencia, cod_produto, cnpj_origem, cnpj_destino, pecas, tipo_origem, excecao_r4
    falta: pd.DataFrame                  # receptoras com necessidade não atendida
    sobra_sku: pd.DataFrame              # cnpj, cod_produto, sobra (saldo transferível parado que ficou na loja)
    bloqueios: dict = field(default_factory=dict)   # contagem de pares barrados por regra


def ordenar_referencias(estado: pd.DataFrame, rank_prod: pd.DataFrame) -> list[str]:
    refs = pd.DataFrame({"referencia": estado["referencia"].unique()}).merge(
        rank_prod[["referencia", "pos_geral"]], on="referencia", how="left")
    return refs.sort_values(["pos_geral", "referencia"], na_position="last")["referencia"].tolist()


def escolher_skus(qtd: int, disponivel: dict, na_receptora: dict, peso: dict, proibidos: set) -> dict:
    """Escolhe `qtd` peças entre os SKUs disponíveis na doadora. Altera `disponivel` e `na_receptora`."""
    enviado: dict = {}
    for _ in range(qtd):
        cand = [s for s, q in disponivel.items() if q > 0 and s not in proibidos]
        if not cand:
            break
        s = min(cand, key=lambda s: (na_receptora.get(s, 0) > 0, na_receptora.get(s, 0),
                                     -peso.get(s, 0), -disponivel[s], s))
        disponivel[s] -= 1
        na_receptora[s] = na_receptora.get(s, 0) + 1
        enviado[s] = enviado.get(s, 0) + 1
    return enviado


def alocar(estado: pd.DataFrame, sku: pd.DataFrame, produtos: pd.DataFrame, rank_prod: pd.DataFrame,
           envios: pd.DataFrame, peso_sku: dict, p: Parametros) -> Resultado:
    ref_de = produtos.set_index("cod_produto")["referencia"]
    sku = sku.assign(referencia=sku["cod_produto"].map(ref_de)).dropna(subset=["referencia"])
    sku_por_ref = {k: g for k, g in sku.groupby("referencia")}
    linhas, faltas = [], []
    sobra_restante: dict[tuple, int] = {}
    barrados = {"R4 sentido proibido": 0, "R5 vai-e-volta": 0}

    for ref in ordenar_referencias(estado, rank_prod):
        g = estado[estado["referencia"] == ref]
        rec = g[g["tipo"] == R.RECEPTORA].sort_values(["posicao", "cobertura"])
        doa = g[g["tipo"].isin(ORDEM_DOADORA)].copy()
        if rec.empty and doa.empty:
            continue
        s = sku_por_ref.get(ref, pd.DataFrame(columns=sku.columns))
        disp = {c: {k: int(v) for k, v in gg.set_index("cod_produto")["transferivel"].items() if v > 0}
                for c, gg in s.groupby("cnpj")}
        na_loja = {c: {k: int(v) for k, v in gg.set_index("cod_produto")["estoque_cob"].items()}
                   for c, gg in s.groupby("cnpj")}
        proib = {c: set(gg.loc[gg["bloqueado"], "cod_produto"]) for c, gg in s.groupby("cnpj")}
        doa["ordem"] = doa["tipo"].map(ORDEM_DOADORA)
        doa["pos_ord"] = -doa["posicao"].fillna(0)            # mais baixa no ranking primeiro
        doa = doa.sort_values(["ordem", "pos_ord", "codigo_loja"])
        oferta = dict(zip(doa["cnpj"], doa["oferta"]))

        for r in rec.itertuples(index=False):
            falta = int(r.necessidade)
            for d in doa.itertuples(index=False):
                if falta <= 0:
                    break
                if oferta[d.cnpj] <= 0:
                    continue
                excecao = False
                if d.fisica and d.posicao < r.posicao:           # doadora acima da receptora
                    if d.tipo == R.PARADA and r.demanda_real > 0:
                        excecao = True
                    else:
                        barrados["R4 sentido proibido"] += 1
                        continue
                if R.bloqueado_vai_e_volta(envios, ref, d.cnpj, r.cnpj, p.anti_vai_e_volta_escopo):
                    barrados["R5 vai-e-volta"] += 1
                    continue
                q = min(falta, oferta[d.cnpj])
                env = escolher_skus(q, disp.setdefault(d.cnpj, {}), na_loja.setdefault(r.cnpj, {}),
                                    peso_sku, proib.get(r.cnpj, set()))
                for cod, n in env.items():
                    linhas.append({"referencia": ref, "cod_produto": cod, "cnpj_origem": d.cnpj,
                                   "cnpj_destino": r.cnpj, "pecas": n, "tipo_origem": d.tipo,
                                   "excecao_r4": excecao})
                n = sum(env.values())
                falta -= n
                oferta[d.cnpj] -= n
            if falta > 0:
                faltas.append({"referencia": ref, "cnpj": r.cnpj, "necessidade": int(r.necessidade),
                               "atendido": int(r.necessidade) - falta, "falta": falta})

        # R6: o que sobrou de peça parada nas doadoras (Matriz entra se a peça está parada lá)
        for d in doa.itertuples(index=False):
            if d.tipo == R.PARADA or (d.tipo == R.CENTRAL and d.parada):
                for cod, q in disp.get(d.cnpj, {}).items():
                    if q > 0:
                        sobra_restante[(d.cnpj, cod)] = q

    cols = ["referencia", "cod_produto", "cnpj_origem", "cnpj_destino", "pecas", "tipo_origem", "excecao_r4"]
    lin = pd.DataFrame(linhas, columns=cols)
    lin = lin.groupby(cols[:4] + cols[5:], as_index=False)["pecas"].sum()[cols] if len(lin) else lin
    sobra = pd.DataFrame([(c, k, q) for (c, k), q in sobra_restante.items()],
                         columns=["cnpj", "cod_produto", "sobra"])
    falta = pd.DataFrame(faltas, columns=["referencia", "cnpj", "necessidade", "atendido", "falta"])
    return Resultado(lin, falta, sobra, barrados)
