"""Etapa 5 do CRM: a lista da semana de cada vendedora (quem chamar, em que dia, por quê e com qual mensagem).

Motivos, em ordem de prioridade (a cliente entra uma vez só, pelo primeiro que valer):
    1 aniversario       aniversário num dia da semana (domingo vai para sábado)
    2 agradecimento     Nova com a primeira compra entre 2 e 8 dias antes do início da semana
    3 segunda_compra    Nova cujo dia 21 a 30 depois da compra cai na semana
    4 vip_novidade      VIP e chegou na loja dela peça no tamanho dela (listas_dias_novidade, com estoque)
    5 chegou_tamanho    Ativa ou Em risco e chegou peça no tamanho e na categoria preferidos
    6 marco             Ativa ou Em risco que completa um marco de dias sem compra (120, 180) na semana
    7 reativacao        Inativa: só preenche o espaço que sobrar

Quem pode entrar: celular válido, carteira de vendedora, loja ou e-commerce (não "Sem loja"), e sem contato
de lista nos últimos listas_intervalo_dias. Fora do CRM, Revendedora, Adormecida e Sem compra não entram.

Dono da lista: a vendedora da carteira; clientes da carteira da loja vão para a vendedora da loja com mais
espaço sobrando, depois das clientes dela; loja sem vendedora com carteira: lista da gerente. E-commerce: lista
da equipe do e-commerce. Limite: listas_contatos_dia por dia, em listas_dias_semana dias (segunda em diante).

Grupo de controle: das clientes escolhidas, listas_pct_controle por sorteio (semente = a semana) não são
chamadas. Ficam no histórico como "controle" para a medição (etapa 6) comparar a compra em 30 dias.
"""
import re
from urllib.parse import quote

import numpy as np
import pandas as pd

MOTIVOS = {  # chave: (prioridade, texto na lista)
    "aniversario": (1, "Aniversário"),
    "agradecimento": (2, "Agradecer a 1ª compra"),
    "segunda_compra": (3, "Convite para a 2ª compra"),
    "vip_novidade": (4, "VIP: novidade no tamanho"),
    "chegou_tamanho": (5, "Chegou no tamanho dela"),
    "marco": (6, "Sem comprar há {dias} dias"),
    "reativacao": (7, "Reativação"),
}
SEGMENTOS_LISTA = {"VIP", "Nova", "Ativa", "Em risco", "Inativa"}
ORIGENS_NOVIDADE = {"Compra", "Transferência"}
DIAS = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado", "Domingo"]


def primeiro_nome(nome) -> str:
    p = str(nome or "").strip().split()
    return p[0].title() if p else ""


def nome_peca(nome: str, tamanho: str) -> str:
    """'SAIA PAPOULA FLOR MARINHO GG' -> 'Saia Papoula Flor Marinho' (tira o tamanho do fim)."""
    p = str(nome).split()
    if p and str(tamanho) and p[-1].upper() == str(tamanho).upper():
        p = p[:-1]
    return " ".join(p).capitalize()


def link_whatsapp(celular: str, texto: str) -> str:
    return f"https://wa.me/55{celular}?text={quote(texto, safe='')}"


def _lista(v) -> list[str]:
    return [x.strip() for x in str(v).split(",") if x.strip()] if pd.notna(v) and v != "" else []


def novidades(entradas: pd.DataFrame, estoque: pd.DataFrame, produtos: pd.DataFrame, lojas: pd.DataFrame,
              inicio: pd.Timestamp, dias: int) -> pd.DataFrame:
    """Produtos que chegaram na loja nos últimos `dias` antes da semana e ainda têm estoque lá."""
    e = entradas[entradas["origem"].isin(ORIGENS_NOVIDADE)].copy()
    e["data"] = pd.to_datetime(e["data"])
    e = e[(e["data"] >= inicio - pd.Timedelta(days=dias)) & (e["data"] < inicio)]
    e = e.groupby(["cnpj", "cod_produto"])["data"].max().rename("chegou").reset_index()
    e = e.merge(estoque[estoque["estoque"] > 0][["cnpj", "cod_produto"]], on=["cnpj", "cod_produto"])
    e = e.merge(produtos[["cod_produto", "nome", "tamanho", "categoria"]], on="cod_produto")
    e = e.merge(lojas[["cnpj", "loja"]], on="cnpj")
    e["peca"] = [nome_peca(n, t) for n, t in zip(e["nome"], e["tamanho"])]
    return e.sort_values(["loja", "chegou", "peca"], ascending=[True, False, True])


def ultima_peca(vendas: pd.DataFrame, produtos: pd.DataFrame) -> pd.DataFrame:
    """Por cliente: a peça e o tamanho da última compra no Microvix."""
    v = vendas[(vendas["tipo_movimento"] == "Venda") & vendas["cod_cliente"].notna()]
    v = v.sort_values(["data", "valor_liquido"]).drop_duplicates("cod_cliente", keep="last")
    v = v.merge(produtos[["cod_produto", "nome", "tamanho"]], on="cod_produto", how="left")
    v["ultima_peca"] = [nome_peca(n, t) if pd.notna(n) else "" for n, t in zip(v["nome"], v["tamanho"])]
    return v.set_index("cod_cliente")[["ultima_peca", "tamanho"]].rename(columns={"tamanho": "ultimo_tamanho"})


def _dia_da_semana(datas: pd.Series, inicio: pd.Timestamp, n_dias: int) -> pd.Series:
    """Índice do dia (0 = segunda) dentro da semana de trabalho; fora dela: NaN; domingo vai para o último dia."""
    d = (pd.to_datetime(datas) - inicio).dt.days
    d = d.where((d >= 0) & (d <= 6))
    return d.clip(upper=n_dias - 1)


def candidatas(seg: pd.DataFrame, nov: pd.DataFrame, historico: pd.DataFrame, inicio: pd.Timestamp, p):
    """Uma linha por cliente que pode entrar na lista, com o motivo de maior prioridade e o dia preferido."""
    s = seg[seg["segmento"].astype(str).isin(SEGMENTOS_LISTA) & seg["tem_whatsapp"].fillna(False).astype(bool)
            & seg["tipo_carteira"].isin(["Vendedora", "Loja", "E-commerce"])].copy()
    if len(historico):
        h = historico[(historico["grupo"] == "lista")
                      & (pd.to_datetime(historico["data_contato"]) > inicio - pd.Timedelta(days=p.listas_intervalo_dias))]
        s = s[~s["cod_cliente"].isin(h["cod_cliente"])]
    fim = inicio + pd.Timedelta(days=6)
    n = p.listas_dias_semana
    seg_ = s["segmento"].astype(str)
    out = []

    # 1 aniversário: a data deste ano (ou do próximo, na virada) que cai na semana
    for ano in {inicio.year, fim.year}:
        ok = s["mes_aniversario"].notna() & s["dia_aniversario"].notna()
        d = pd.to_datetime(pd.DataFrame({"year": ano, "month": s.loc[ok, "mes_aniversario"].astype(int),
                                         "day": s.loc[ok, "dia_aniversario"].astype(int)}), errors="coerce")
        dia = _dia_da_semana(d, inicio, n)
        out.append(pd.DataFrame({"cod_cliente": s.loc[ok, "cod_cliente"], "motivo": "aniversario",
                                 "dia_pref": dia}).dropna(subset=["dia_pref"]))
    # 2 e 3: Nova
    pc = pd.to_datetime(s["primeira_compra"])
    dd = (inicio - pc).dt.days
    m = (seg_ == "Nova") & dd.between(2, 8)
    out.append(pd.DataFrame({"cod_cliente": s.loc[m, "cod_cliente"], "motivo": "agradecimento", "dia_pref": 0.0}))
    m = (seg_ == "Nova") & (pc + pd.Timedelta(days=21) <= fim) & (pc + pd.Timedelta(days=30) >= inicio)
    d21 = (pc + pd.Timedelta(days=21)).where(lambda x: x > inicio, inicio)
    out.append(pd.DataFrame({"cod_cliente": s.loc[m, "cod_cliente"], "motivo": "segunda_compra",
                             "dia_pref": _dia_da_semana(d21[m], inicio, n)}))
    # 4 e 5: peça que chegou na loja da carteira, no tamanho (e na categoria, para a 5)
    sugest = {}
    if len(nov):
        por_loja = {l: g for l, g in nov.groupby("loja")}
        for c, sg, loja, tams, cats in zip(s["cod_cliente"], seg_, s["loja_carteira"], s["tamanhos_preferidos"],
                                           s["categorias_preferidas"]):
            g = por_loja.get(loja)
            tams = _lista(tams)
            if g is None or not tams or sg not in {"VIP", "Ativa", "Em risco"}:
                continue
            g = g[g["tamanho"].isin(tams)]
            if sg != "VIP":
                g = g[g["categoria"].isin(_lista(cats))]
            if len(g):
                sugest[c] = (("vip_novidade" if sg == "VIP" else "chegou_tamanho"), g["peca"].iloc[0])
    out.append(pd.DataFrame({"cod_cliente": list(sugest), "motivo": [v[0] for v in sugest.values()],
                             "dia_pref": np.nan}))
    # 6 marcos de dias sem compra
    uc = pd.to_datetime(s["ultima_compra"])
    for marco in sorted(p.listas_marcos_dias):
        d = uc + pd.Timedelta(days=marco)
        m = seg_.isin(["Ativa", "Em risco"]) & (d >= inicio) & (d <= fim)
        out.append(pd.DataFrame({"cod_cliente": s.loc[m, "cod_cliente"], "motivo": "marco",
                                 "dia_pref": _dia_da_semana(d[m], inicio, n), "marco": marco}))
    # 7 reativação
    m = seg_ == "Inativa"
    out.append(pd.DataFrame({"cod_cliente": s.loc[m, "cod_cliente"], "motivo": "reativacao", "dia_pref": np.nan}))

    c = pd.concat([o for o in out if len(o)], ignore_index=True)
    c["prioridade"] = c["motivo"].map(lambda k: MOTIVOS[k][0])
    c = c.sort_values(["cod_cliente", "prioridade"]).drop_duplicates("cod_cliente")
    c["peca_sugerida"] = c["cod_cliente"].map(lambda k: sugest.get(k, (None, ""))[1])
    c.loc[~c["motivo"].isin(["vip_novidade", "chegou_tamanho"]), "peca_sugerida"] = ""
    return c.merge(s, on="cod_cliente", how="left")


def _escolher_dia(carga: list, pref, cap: int) -> int:
    """Dia preferido se tiver espaço; senão o seguinte com espaço, depois o anterior. Sem preferência: o dia
    menos carregado (o primeiro, no empate)."""
    n = len(carga)
    if pd.notna(pref):
        pref = int(pref)
        ordem = list(range(pref, n)) + list(range(pref - 1, -1, -1))
    else:
        ordem = sorted(range(n), key=lambda i: (carga[i], i))
    return next(i for i in ordem if carga[i] < cap)


def distribuir(cand: pd.DataFrame, donos_loja: dict, p) -> pd.DataFrame:
    """Escolhe as clientes de cada dono até o limite e põe cada uma num dia.
    donos_loja: loja -> cod_vendedor com carteira (recebem as clientes da carteira da loja)."""
    cap, n = p.listas_contatos_dia, p.listas_dias_semana
    c = cand.copy()
    c["dono"] = np.where(c["tipo_carteira"] == "Vendedora",
                         "V" + c["cod_vendedor_carteira"].astype("Int64").astype(str),
                         np.where(c["tipo_carteira"] == "E-commerce", "ECOM", ""))
    c = c.sort_values(["prioridade", "valor_janela_vip", "ultima_compra", "cod_cliente"],
                      ascending=[True, False, False, True], na_position="last")
    carga, linhas = {}, []

    def por(r, dono):
        dias = carga.setdefault(dono, [0] * n)
        if sum(dias) >= cap * n:
            return
        d = _escolher_dia(dias, r["dia_pref"], cap)
        dias[d] += 1
        linhas.append({**r.to_dict(), "dono": dono, "dia": d})

    # 1º as clientes da própria carteira (vendedora e e-commerce), depois as da carteira da loja
    for _, r in c[c["dono"] != ""].iterrows():
        por(r, r["dono"])
    for _, r in c[c["dono"] == ""].iterrows():
        vs = donos_loja.get(r["loja_carteira"], [])
        if vs:
            dono = min((f"V{v}" for v in vs), key=lambda d: (sum(carga.setdefault(d, [0] * n)), d))
        else:
            dono = f"L{r['loja_carteira']}"
        por(r, dono)
    return pd.DataFrame(linhas)


def sortear_controle(lista: pd.DataFrame, inicio: pd.Timestamp, pct: float) -> pd.Series:
    """True = grupo de controle. Sorteio reproduzível: a mesma semana dá o mesmo sorteio."""
    rng = np.random.default_rng(int(inicio.strftime("%Y%m%d")))
    ordem = lista["cod_cliente"].sort_values()
    u = pd.Series(rng.random(len(ordem)), index=ordem.values)
    return lista["cod_cliente"].map(u) < pct


def mensagem(r, p, nomes_vend: dict) -> str:
    loja = re.sub(r"^\d+\s*-\s*", "", str(r["loja_carteira"] or "")).strip()
    if r["dono"] == "ECOM":
        assinatura = "a equipe da Karamello online"
    elif str(r["dono"]).startswith("V"):
        assinatura = f"a {primeiro_nome(nomes_vend.get(int(r['dono'][1:]), ''))}, da Karamello {loja}"
    else:
        assinatura = f"a equipe da Karamello {loja}"
    return p.mensagens[r["motivo"]].format(nome=primeiro_nome(r["nome"]), assinatura=assinatura,
                                           peca=r["peca_sugerida"] or "", dias=int(r["marco"]) if pd.notna(r.get("marco")) else 0).strip()


def montar(seg, vendas, produtos, lojas, entradas, estoque, historico, vendedoras, inicio, p):
    """Lista da semana: uma linha por cliente escolhida (lista ou controle), com dia, motivo, mensagem e link."""
    nov = novidades(entradas, estoque, produtos, lojas, inicio, p.listas_dias_novidade)
    cand = candidatas(seg, nov, historico, inicio, p)
    if cand.empty:
        return cand
    com_carteira = seg[seg["tipo_carteira"] == "Vendedora"]
    donos_loja = {l: sorted(g["cod_vendedor_carteira"].dropna().astype(int).unique())
                  for l, g in com_carteira.groupby("loja_carteira")}
    lst = distribuir(cand, donos_loja, p)
    if lst.empty:
        return lst
    nomes = dict(zip(vendedoras["cod_vendedor"], vendedoras["nome_vendedor"]))
    lst["controle"] = sortear_controle(lst, inicio, p.listas_pct_controle)
    lst["data_contato"] = inicio + pd.to_timedelta(lst["dia"], unit="D")
    lst["dia_semana"] = lst["dia"].map(lambda i: DIAS[int(i)])
    lst["motivo_texto"] = [MOTIVOS[m][1].format(dias=int(k) if pd.notna(k) else "")
                           for m, k in zip(lst["motivo"], lst.get("marco", pd.Series(np.nan, index=lst.index)))]
    lst["mensagem"] = [mensagem(r, p, nomes) for _, r in lst.iterrows()]
    lst["link"] = [link_whatsapp(c, m) for c, m in zip(lst["celular"], lst["mensagem"])]
    lst["responsavel"] = [("Equipe e-commerce" if d == "ECOM" else
                           nomes.get(int(d[1:]), f"Vendedora {d[1:]}") if d.startswith("V") else
                           f"Gerente {d[1:]}") for d in lst["dono"]]
    up = ultima_peca(vendas, produtos)
    lst = lst.join(up, on="cod_cliente")
    return lst.sort_values(["loja_carteira", "responsavel", "dia", "prioridade"]).reset_index(drop=True)
