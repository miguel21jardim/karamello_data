"""Distribuição por SKU (Anexo T1 v3.1, seções C a E). Dois cálculos separados:

alocar_entre_lojas (relatório 1 · Loja → Loja), sobre o estoque real:
  - destinos (C1: loja física que vendeu o SKU nos 30 dias) do topo do ranking de lojas para baixo;
  - origem: loja física mais baixa no ranking que o destino (L3), com O − D >= diferença mínima (L1);
    entre várias origens válidas, a de maior O − D; empate, a mais baixa no ranking;
  - quanto (L2, Equilíbrio): metade da diferença, para baixo, limitado pelo Teto de venda (C2) e pelo saldo físico
    da origem; O e D são atualizados a cada movimento e o destino segue recebendo enquanto houver origem válida;
  - a loja que cedeu o SKU na rodada não recebe o mesmo SKU na rodada (evita peça que só passa pela loja);
  - L4: loja que recebeu a referência há menos de 14 dias não cede. L5 resulta de L2 (a origem fica com >= D + q).

alocar_matriz (relatório 2 · Matriz → Lojas), sobre o estoque depois do relatório 1 (ou o real, M5):
  - destinos (M1): loja física que vendeu o SKU e tem D = 0, do topo do ranking para baixo (M4);
  - quanto (M2): até o Teto de venda, limitado ao saldo transferível da Matriz (M3: pode ceder tudo).

C3 nos dois: referência nova, SKU com saldo negativo ou transferência sem par (nas duas pontas) e vai-e-volta
(o destino enviou a referência nos últimos 30 dias) ficam de fora.
"""
from dataclasses import dataclass, field

import pandas as pd

from . import regras as R
from .config import Parametros

COLS = ["referencia", "cod_produto", "cnpj_origem", "cnpj_destino", "pecas", "o_no_momento", "d_no_momento"]


@dataclass
class Resultado:
    linhas: pd.DataFrame                  # COLS: uma linha por SKU x origem x destino
    depois: dict                          # (cnpj, cod_produto) -> O/D depois das linhas deste relatório
    barrados: dict = field(default_factory=dict)   # contagem por regra (SKU x loja, antes de escolher)


def _linhas(movs: list[dict]) -> pd.DataFrame:
    d = pd.DataFrame(movs, columns=COLS)
    if d.empty:
        return d
    # vários movimentos do mesmo par viram uma linha; O e D do primeiro movimento (o de maior diferença)
    return (d.groupby(COLS[:4], as_index=False, sort=False)
            .agg(pecas=("pecas", "sum"), o_no_momento=("o_no_momento", "first"),
                 d_no_momento=("d_no_momento", "first")))[COLS]


def alocar_entre_lojas(t: pd.DataFrame, envios: pd.DataFrame, p: Parametros) -> Resultado:
    fis = t[t["fisica"]]
    movs: list[dict] = []
    depois: dict = {}
    barrados = {"C3 referência nova": 0, "C3 vai-e-volta": 0, "L4 recém-recebida (não cede)": 0}
    for (ref, cod), g in fis.groupby(["referencia", "cod_produto"], sort=False):
        if g["nova"].iat[0]:
            barrados["C3 referência nova"] += int(g["vende"].sum())
            continue
        g = g.set_index("cnpj")
        atual = g["atual"].to_dict()
        disp = g["transferivel"].to_dict()
        pos = g["posicao"].to_dict()
        livre = g.index[~g["bloqueado"]]
        origens = [c for c in livre if not g.at[c, "recem_recebida"]]
        barrados["L4 recém-recebida (não cede)"] += int((g.loc[livre, "recem_recebida"] &
                                                        (g.loc[livre, "atual"] >= p.diferenca_minima)).sum())
        cedeu: set = set()
        destinos = g.loc[livre][g.loc[livre, "vende"]].sort_values(["posicao", "codigo_loja"]).index
        for d in destinos:
            if d in cedeu:
                continue
            teto = int(g.at[d, "teto"])
            bloq_vv = {o for o in origens if R.bloqueado_vai_e_volta(envios, ref, o, d, p.anti_vai_e_volta_escopo)}
            if bloq_vv and any(pos[o] > pos[d] for o in origens):
                barrados["C3 vai-e-volta"] += 1
                if p.anti_vai_e_volta_escopo == "loja":
                    continue                       # o destino enviou a referência: não recebe de ninguém
            while atual[d] < teto:
                cand = []
                for o in origens:
                    if o == d or pos[o] <= pos[d] or o in bloq_vv or disp[o] <= 0:
                        continue
                    dif = atual[o] - atual[d]
                    if dif < p.diferenca_minima:
                        continue
                    q = min(dif // 2, teto - atual[d], disp[o])
                    if q > 0:
                        cand.append((-dif, -pos[o], o, q))
                if not cand:
                    break
                _, _, o, q = min(cand)
                movs.append({"referencia": ref, "cod_produto": cod, "cnpj_origem": o, "cnpj_destino": d,
                             "pecas": q, "o_no_momento": atual[o], "d_no_momento": atual[d]})
                atual[o] -= q
                disp[o] -= q
                atual[d] += q
                cedeu.add(o)
        for c in g.index:
            depois[(c, cod)] = atual[c]
    return Resultado(_linhas(movs), depois, barrados)


def alocar_matriz(t: pd.DataFrame, envios: pd.DataFrame, p: Parametros, base: dict | None = None) -> Resultado:
    """`base`: (cnpj, cod_produto) -> D a usar no destino (o `depois` do relatório 1). None = estoque real."""
    movs: list[dict] = []
    depois: dict = {}
    barrados = {"C3 referência nova": 0, "C3 vai-e-volta": 0, "M4 Matriz sem peças para todas": 0}
    for (ref, cod), g in t.groupby(["referencia", "cod_produto"], sort=False):
        mat = g[~g["fisica"]]
        if mat.empty or mat["bloqueado"].any() or int(mat["transferivel"].sum()) <= 0:
            continue
        cm = mat["cnpj"].iat[0]
        disp = int(mat["transferivel"].sum())
        dest = g[g["fisica"] & g["vende"] & ~g["bloqueado"]].sort_values(["posicao", "codigo_loja"])
        if dest.empty:
            continue
        if g["nova"].iat[0]:
            barrados["C3 referência nova"] += len(dest)
            continue
        matriz_antes = int(mat["atual"].sum())
        for x in dest.itertuples(index=False):
            d_atual = int(base.get((x.cnpj, cod), x.atual)) if base is not None else int(x.atual)
            if d_atual != 0:
                continue
            if R.bloqueado_vai_e_volta(envios, ref, cm, x.cnpj, p.anti_vai_e_volta_escopo):
                barrados["C3 vai-e-volta"] += 1
                continue
            if disp <= 0:
                barrados["M4 Matriz sem peças para todas"] += 1
                continue
            q = min(int(x.teto), disp)
            movs.append({"referencia": ref, "cod_produto": cod, "cnpj_origem": cm, "cnpj_destino": x.cnpj,
                         "pecas": q, "o_no_momento": matriz_antes - (int(mat["transferivel"].sum()) - disp),
                         "d_no_momento": 0})
            disp -= q
            depois[(x.cnpj, cod)] = q
        depois[(cm, cod)] = matriz_antes - (int(mat["transferivel"].sum()) - disp)
    return Resultado(_linhas(movs), depois, barrados)
