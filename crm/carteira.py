"""Etapa 4 do CRM: de quem é cada cliente (carteira da vendedora, da loja ou do e-commerce).

Regras (documento "Estratégia de CRM Karamello", 18/12/2026):
    - Entram as clientes do CRM: todo segmento menos Fora do CRM e Sem compra.
    - A cliente fica com a vendedora que mais vendeu para ela (faturamento líquido) nos últimos
      carteira_janela_dias; no empate, a da compra mais recente. Sem compra na janela: todo o histórico.
      A loja da carteira é a loja dessas vendas.
    - Vendedora que pode ter carteira: ativa no cadastro, sem data de saída, fora dos usuários genéricos
      (carteira_usuarios_fora) e com pelo menos carteira_min_cupons cupons na loja nos últimos
      carteira_dias_vendedora_ativa dias.
    - Vendedora que não pode (desligada, sem venda recente, usuário genérico): as clientes dela vão, uma a uma
      e da mais valiosa para a menos, para a colega da mesma loja com a menor carteira.
    - Loja sem nenhuma vendedora que possa: carteira da loja.
    - E-commerce (loja com codigo_loja 1): carteira do e-commerce, separada das lojas.
    - Revendedora: carteira da loja (contato próprio, sem régua de varejo).
    - Só histórico no Alterdata: carteira da loja do cadastro (classe_cliente do Microvix). "MATRIZ" ou vazio
      não diz a loja: fica "Sem loja".
    - ref/crm_carteira.csv (cod_cliente, cod_vendedor) passa a cliente para a vendedora indicada; vale só se
      ela pode ter carteira.
"""
import heapq

import pandas as pd

from crm.clientes import sem_acento

TIPOS = ["Vendedora", "Loja", "E-commerce", "Sem loja"]
SEGMENTOS_FORA = {"Fora do CRM", "Sem compra"}


def _loja_por_nome(lojas: pd.DataFrame) -> dict:
    """'5 - MEIER' -> '5 - Méier': casa pelo nome sem número, acento e caixa. Só lojas físicas."""
    fis = lojas[lojas["codigo_loja"] != 1]
    return {sem_acento(str(n).split(" - ", 1)[-1]): n for n in fis["loja"]}


def loja_do_cadastro(classe: pd.Series, lojas: pd.DataFrame) -> pd.Series:
    mapa = _loja_por_nome(lojas)
    return classe.map(lambda c: mapa.get(sem_acento(str(c).split(" - ", 1)[-1])) if pd.notna(c) else None)


def vendedoras_aptas(vendas: pd.DataFrame, vendedoras: pd.DataFrame, lojas: pd.DataFrame,
                     data_ref: pd.Timestamp, p) -> pd.DataFrame:
    """Uma linha por (loja, cod_vendedor) que pode ter carteira, com os cupons do período."""
    ini = data_ref - pd.Timedelta(days=p.carteira_dias_vendedora_ativa - 1)
    v = vendas[(vendas["tipo_movimento"] == "Venda") & (pd.to_datetime(vendas["data"]) >= ini)]
    v = v.merge(lojas[["cnpj", "loja", "codigo_loja"]], on="cnpj", how="inner")
    v = v[v["codigo_loja"] != 1]
    c = v.groupby(["loja", "cod_vendedor"])["documento_id"].nunique().rename("cupons").reset_index()
    c = c[c["cupons"] >= p.carteira_min_cupons]
    vd = vendedoras.copy()
    fora = {sem_acento(n) for n in p.carteira_usuarios_fora}
    ok = vd["ativo"].fillna(True).astype(bool) & vd["data_saida"].isna() & \
        ~vd["nome_vendedor"].map(sem_acento).isin(fora)
    return c[c["cod_vendedor"].isin(vd.loc[ok, "cod_vendedor"])].reset_index(drop=True)


def principal_12m(vendas: pd.DataFrame, lojas: pd.DataFrame, data_ref: pd.Timestamp, janela: int) -> pd.DataFrame:
    """Por cliente: a (loja, vendedora) que mais vendeu na janela (ou em todo o histórico, se nada na janela)."""
    v = vendas[vendas["cod_cliente"].notna() & (vendas["cod_cliente"] != 1)].copy()
    v["data"] = pd.to_datetime(v["data"])
    v = v.merge(lojas[["cnpj", "loja", "codigo_loja"]], on="cnpj", how="left")
    v["na_janela"] = v["data"] >= data_ref - pd.Timedelta(days=janela - 1)
    tem_janela = v.groupby("cod_cliente")["na_janela"].transform("any")
    v = v[v["na_janela"] | ~tem_janela]
    v["ult"] = v["data"].where(v["tipo_movimento"] == "Venda")
    g = (v.groupby(["cod_cliente", "loja", "codigo_loja", "cod_vendedor"], dropna=False)
         .agg(valor=("valor_liquido", "sum"), ult=("ult", "max")).reset_index())
    g = g.sort_values(["cod_cliente", "valor", "ult", "cod_vendedor"], ascending=[True, False, False, True])
    return g.drop_duplicates("cod_cliente").set_index("cod_cliente")


def atribuir(seg: pd.DataFrame, vendas: pd.DataFrame, vendedoras: pd.DataFrame, lojas: pd.DataFrame,
             ajustes: pd.DataFrame, data_ref: pd.Timestamp, p) -> pd.DataFrame:
    """seg: clientes_segmentos (cod_cliente, segmento, revendedora, loja_cadastro, valor_janela_vip).
    Devolve uma linha por cliente do CRM: tipo_carteira, loja_carteira, cod_vendedor_carteira, motivo_carteira."""
    cli = seg[~seg["segmento"].astype(str).isin(SEGMENTOS_FORA)][
        ["cod_cliente", "segmento", "revendedora", "loja_cadastro", "valor_janela_vip"]].copy()
    cli = cli.set_index("cod_cliente")
    aptas = vendedoras_aptas(vendas, vendedoras, lojas, data_ref, p)
    apta = set(zip(aptas["loja"], aptas["cod_vendedor"]))
    prin = principal_12m(vendas, lojas, data_ref, p.carteira_janela_dias).reindex(cli.index)
    loja_cad = loja_do_cadastro(cli["loja_cadastro"], lojas)

    tipo = pd.Series(pd.NA, index=cli.index, dtype="object")
    loja = pd.Series(pd.NA, index=cli.index, dtype="object")
    vend = pd.Series(pd.NA, index=cli.index, dtype="Int64")
    motivo = pd.Series(pd.NA, index=cli.index, dtype="object")
    tem_mvx = prin["loja"].notna()
    ecom = tem_mvx & (prin["codigo_loja"] == 1)
    rev = cli["revendedora"].fillna(False).astype(bool)

    # revendedora: loja das compras, senão a do cadastro
    m = rev & ~ecom
    tipo[m], loja[m], motivo[m] = "Loja", prin["loja"].where(tem_mvx, loja_cad)[m], "Revendedora: contato da loja"
    m = ecom
    tipo[m], loja[m], motivo[m] = "E-commerce", prin["loja"][m], "Cliente do e-commerce"
    m = tem_mvx & ~ecom & ~rev
    loja[m] = prin["loja"][m]
    par_ok = pd.Series([(l, v) in apta for l, v in zip(prin["loja"], prin["cod_vendedor"])], index=cli.index)
    ok = m & par_ok
    tipo[ok], vend[ok], motivo[ok] = "Vendedora", prin["cod_vendedor"][ok], "Vendedora que mais vendeu"
    orfas = m & ~par_ok
    sem_mvx = ~tem_mvx & ~rev
    tipo[sem_mvx], loja[sem_mvx], motivo[sem_mvx] = "Loja", loja_cad[sem_mvx], "Só histórico no Alterdata"
    sem_loja = tipo.eq("Loja") & loja.isna()
    tipo[sem_loja], motivo[sem_loja] = "Sem loja", motivo[sem_loja] + " (cadastro sem loja definida)"

    # ajustes manuais (antes da redistribuição, para contarem no tamanho das carteiras)
    if len(ajustes):
        aj = ajustes.copy()
        aj["cod_cliente"] = pd.to_numeric(aj["cod_cliente"], errors="coerce").astype("Int64")
        aj["cod_vendedor"] = pd.to_numeric(aj["cod_vendedor"], errors="coerce").astype("Int64")
        aj = aj.dropna(subset=["cod_cliente", "cod_vendedor"]).drop_duplicates("cod_cliente", keep="last")
        loja_da_vend = (aptas.sort_values("cupons", ascending=False).drop_duplicates("cod_vendedor")
                        .set_index("cod_vendedor")["loja"])
        for c, vd in zip(aj["cod_cliente"], aj["cod_vendedor"]):
            if c not in cli.index or vd not in loja_da_vend.index:
                continue
            l = loja.get(c) if (loja.get(c), vd) in apta else loja_da_vend[vd]
            tipo[c], loja[c], vend[c], motivo[c] = "Vendedora", l, vd, "Ajuste manual (ref/crm_carteira.csv)"
            orfas[c] = False

    # órfãs: colega da mesma loja com a menor carteira, da cliente mais valiosa para a menos
    tam = vend[tipo.eq("Vendedora")].groupby(loja[tipo.eq("Vendedora")]).value_counts()
    filas = {}
    for l, vd in apta:
        filas.setdefault(l, []).append((int(tam.get((l, vd), 0)), int(vd)))
    for f in filas.values():
        heapq.heapify(f)
    ordem = cli.loc[orfas, "valor_janela_vip"].sort_values(ascending=False).index
    for c in ordem:
        f = filas.get(loja[c])
        if not f:
            tipo[c], motivo[c] = "Loja", "Loja sem vendedora com carteira"
            continue
        n, vd = heapq.heappop(f)
        tipo[c], vend[c], motivo[c] = "Vendedora", vd, "Redistribuída: vendedora sem carteira"
        heapq.heappush(f, (n + 1, vd))

    return pd.DataFrame({"tipo_carteira": tipo, "loja_carteira": loja, "cod_vendedor_carteira": vend,
                         "motivo_carteira": motivo}).rename_axis("cod_cliente").reset_index()
