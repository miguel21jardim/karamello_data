"""Histórico de estoque (saldo diário) e ciclo de vida dos produtos.

Rodar depois do transform.py (usa curated/fato_estoque, fato_vendas e dim_produto):
    python estoque_historico.py                      # coleção atual (detectada como no gold.py)
    python estoque_historico.py --colecao "VERAO 26" # força uma coleção
    python estoque_historico.py --todas-colecoes     # ciclo de vida de todas as coleções
    python estoque_historico.py --por-deposito       # grava também o saldo diário por depósito
    python estoque_historico.py --forcar             # segue para o ciclo de vida mesmo com acurácia baixa
    python estoque_historico.py --detalhe            # + contagens, hipóteses, transferências e premissas

Etapas:
    1. data/curated/fato_movimento_estoque.parquet   livro-razão (uma linha por item movimentado)
    2. data/curated/fato_saldo_diario.parquet        saldo diário por dia x CNPJ x SKU
    3. data/gold/validacao_estoque/validacao_saldo_estoque.xlsx   saldo reconstruído x Microvix, negativos,
                                                                  transferências
    4. data/gold/ciclo_vida/ciclo_vida_*.xlsx e data/gold/evolucao_estoque/evolucao_estoque_semanal*.xlsx
       (cada pasta com parquet/*.parquet para o Power BI)

Regras e limiares: estoque/config.py. Premissas: README.md (seção "Histórico de estoque").
Código de saída: 0 ok; 1 erro; 3 acurácia abaixo do mínimo (parou antes do ciclo de vida).
"""
import argparse
import csv
import datetime as dt
import sys

import duckdb
import pandas as pd

from estoque import ciclo_vida as CV
from estoque import config as C
from estoque import validacao as V
from estoque.dicionario import dicionario
from estoque.movimento import construir_movimento, ler_movimento_raw, ler_naturezas
from estoque.saida import salvar_excel, salvar_parquet
from estoque.saldo import saldo_diario
from log_etapa import CODIGO_ALERTA, alerta, ativar_detalhe, aviso, com_detalhe, detalhe
from log_etapa import titulo as titulo_detalhe

pd.set_option("display.width", 200)
pd.set_option("display.max_columns", 30)

PREMISSAS = []   # premissas e pontos em aberto, impressas no final (só com --detalhe)


def titulo(t):
    titulo_detalhe(t)


def carregar_lojas() -> dict:
    with open(C.REF / "lojas.csv", encoding="utf-8") as f:
        return {r["cnpj"]: f"{r['codigo_loja']} - {r['nome_loja']}" for r in csv.DictReader(f)}


def conferir_raw(con):
    """Última extração e último timestamp por loja: o filtro de cancelado/excluído vale para o estado atual."""
    caminho = (C.RAW / "LinxMovimento").as_posix()
    df = con.sql(f"""
    select _cnpj_consulta as cnpj, max(_extraido_em) as ultima_extracao,
           max(try_cast("timestamp" as bigint)) as maior_timestamp,
           max(try_cast(dt_update as timestamp)) as ultimo_dt_update
    from read_parquet('{caminho}/**/*.parquet', union_by_name = true) group by 1 order by 1
    """).df()
    detalhe(df.to_string(index=False))
    velho = pd.to_datetime(df["ultima_extracao"]).min()
    if (pd.Timestamp.now() - velho).days >= 2:
        aviso(f"a extração mais antiga do LinxMovimento é de {velho:%d/%m/%Y}; rode o extract antes para "
              "pegar cancelamentos recentes.")
    return df


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--colecao", help="força a coleção (texto igual ao desc_colecao)")
    ap.add_argument("--todas-colecoes", action="store_true", help="ciclo de vida de todas as coleções")
    ap.add_argument("--por-deposito", action="store_true", help="grava também o saldo diário por depósito")
    ap.add_argument("--forcar", action="store_true", help="calcula o ciclo de vida mesmo com acurácia baixa")
    ap.add_argument("--data-fim", help="data final do saldo (AAAA-MM-DD); padrão: último movimento")
    ap.add_argument("--detalhe", action="store_true", help="mostra contagens, hipóteses e premissas")
    args = ap.parse_args()
    ativar_detalhe(args.detalhe)

    con = duckdb.connect()
    lojas = carregar_lojas()

    # ------------------------------------------------------------------ Etapa 1
    titulo("Etapa 1: livro-razão de movimentações (fato_movimento_estoque)")
    detalhe("Última extração por loja (o upsert pega a versão mais recente de cada item):")
    conferir_raw(con)
    raw = ler_movimento_raw(con)
    naturezas = ler_naturezas(con)
    if naturezas is None:
        PREMISSAS.append("LinxNaturezaOperacao não ingerida: baixar_estoque não foi usado (sinal padrão da "
                         "operação). Hoje não há operação N nem C nos dados, então o impacto é nulo.")
    mov, cont = construir_movimento(raw, naturezas)
    detalhe(f"Linhas lidas (após upsert): {cont['linhas_lidas']:,}")
    detalhe(f"  - canceladas: {cont['filtradas_cancelado']:,}")
    detalhe(f"  - excluídas (não canceladas): {cont['filtradas_excluido_nao_cancelado']:,}")
    detalhe(f"  = válidas: {cont['linhas_validas']:,}   sem efeito no saldo: {cont['sem_efeito_no_saldo']:,}")
    detalhe("Por categoria:")
    detalhe(cont["por_categoria"].to_string(index=False))
    detalhe(f"Operação N (neutro): {cont['neutro_por_tipo']['linhas'].sum() if len(cont['neutro_por_tipo']) else 0} "
          f"· C (nota substitutiva, ignorada): {cont['nota_substitutiva']} "
          f"· reservas em aberto (sem efeito): {cont['reserva_valida']} "
          f"· itens em depósito fora do saldo ({', '.join(C.DEPOSITOS_FORA_DO_SALDO)}): "
          f"{cont['deposito_fora_do_saldo']}")
    if len(cont["neutro_por_tipo"]):
        detalhe(cont["neutro_por_tipo"].to_string(index=False))
    salvar_parquet(C.CURATED / "fato_movimento_estoque.parquet", mov)
    print(f"livro-razão: {len(mov):,} linhas válidas ({cont['filtradas_cancelado']:,} canceladas fora)")

    # ------------------------------------------------------------------ Etapa 2
    titulo("Etapa 2: saldo diário (fato_saldo_diario)")
    hoje = pd.Timestamp(dt.date.today())
    data_fim = pd.Timestamp(args.data_fim) if args.data_fim else min(mov["data_movimento"].max(), hoje)
    futuros = mov[mov["data_movimento"] > data_fim]
    if len(futuros):
        aviso(f"{len(futuros)} movimentos com data após {data_fim:%d/%m/%Y} ficaram de fora.")
    saldo = saldo_diario(mov, data_fim)
    salvar_parquet(C.CURATED / "fato_saldo_diario.parquet", saldo)
    print(f"saldo diário: {len(saldo):,} linhas ({saldo.groupby(['cnpj', 'cod_produto']).ngroups:,} "
          f"SKU x loja, de {saldo['data'].min():%d/%m/%Y} a {data_fim:%d/%m/%Y})")
    if args.por_deposito:
        sd = saldo_diario(mov, data_fim, chave=C.CHAVE_SALDO + ["deposito"])
        salvar_parquet(C.CURATED / "fato_saldo_diario_deposito.parquet", sd)
        print(f"fato_saldo_diario_deposito: {len(sd):,} linhas")

    # ------------------------------------------------------------------ Etapa 3
    titulo("Etapa 3: validação")
    estoque_atual = pd.read_parquet(C.CURATED / "fato_estoque.parquet")
    fato_vendas = pd.read_parquet(C.CURATED / "fato_vendas.parquet")
    transf, depara = V.parear_transferencias(mov)
    comp = V.comparar_saldo_atual(saldo, mov, estoque_atual, transf)
    geral, por_loja = V.resumo_comparacao(comp, lojas)
    hip = V.hipoteses_divergencia(comp)
    neg = V.saldos_negativos(saldo, comp)
    balanco = V.ajustes_de_balanco(mov, saldo, lojas)
    vendas = V.conferir_vendas(mov, fato_vendas)
    res_transf = V.resumo_transferencias(transf)

    g = geral.set_index("indicador")["valor"]
    acuracia = g["pct_batem_com_saldo"]
    dif_vendas = vendas["diferenca"].abs().sum()
    print(f"validação: {acuracia:.2%} dos SKU x loja com saldo batem com o Microvix "
          f"(mínimo {C.ACURACIA_MINIMA:.0%}) · {int(g['skus_loja_divergentes'])} divergentes "
          f"({g['soma_diferencas_absolutas']:g} pç) · vendas razão x fato_vendas: {dif_vendas:g} pç")
    if dif_vendas:
        aviso(f"vendas do livro-razão diferem da fato_vendas em {dif_vendas:g} pç (aba 'Vendas x relatórios')")
    detalhe(f"SKU x loja comparados: {int(g['skus_loja_comparados']):,} · batem: {g['pct_batem']:.2%}")
    detalhe(por_loja[["loja", "skus_loja_com_saldo", "pct_batem_com_saldo", "skus_loja_divergentes",
                      "diferenca_liquida"]].to_string(index=False))
    detalhe("Hipóteses das divergências:")
    detalhe(hip[hip["skus_loja"] > 0].to_string(index=False))
    detalhe(f"Saldo negativo: {len(neg)} SKU x loja tiveram saldo < 0 em algum dia "
            f"({int((neg['ultimo_dia_negativo'] == data_fim).sum()) if len(neg) else 0} ainda negativos hoje)")
    if len(neg):
        detalhe(neg.groupby("hipotese").size().rename("skus_loja").to_string())
    detalhe("Transferências entre filiais (saída x entrada):")
    detalhe(res_transf.to_string(index=False))
    inventario_txt = ("LinxProdutosInventario não está ingerida: sem comparação com inventário. A aba "
                      "'Balanços' usa os 'Balanço do item' do Microvix (contagens físicas) como referência.")
    if C.RAW_INVENTARIO.exists():
        inventario_txt = ("LinxProdutosInventario encontrada, mas a comparação ainda não foi implementada "
                          "(formato não validado).")
    PREMISSAS.append(inventario_txt)

    resumo = pd.concat([
        geral.assign(valor=geral["valor"].astype(object)),
        pd.DataFrame([
            {"indicador": "data_referencia", "valor": f"{data_fim:%d/%m/%Y}"},
            {"indicador": "acuracia_minima_configurada", "valor": C.ACURACIA_MINIMA},
            {"indicador": "skus_loja_com_saldo_negativo_em_algum_dia", "valor": len(neg)},
            {"indicador": "diferenca_vendas_razao_x_fato_vendas_pecas", "valor": dif_vendas},
            {"indicador": "transferencias_itens_sem_par",
             "valor": int((transf["situacao"] != "ok").sum())},
            {"indicador": "inventario", "valor": inventario_txt},
        ])], ignore_index=True)
    regras = pd.concat([
        cont["por_categoria"].assign(grupo="categoria_movimento"),
        pd.DataFrame([
            {"grupo": "filtro", "categoria_movimento": "lidas (após upsert)", "linhas": cont["linhas_lidas"]},
            {"grupo": "filtro", "categoria_movimento": "canceladas", "linhas": cont["filtradas_cancelado"]},
            {"grupo": "filtro", "categoria_movimento": "excluídas (não canceladas)",
             "linhas": cont["filtradas_excluido_nao_cancelado"]},
            {"grupo": "filtro", "categoria_movimento": "N (neutro)",
             "linhas": int(cont["neutro_por_tipo"]["linhas"].sum()) if len(cont["neutro_por_tipo"]) else 0},
            {"grupo": "filtro", "categoria_movimento": "C (nota substitutiva, ignorada)",
             "linhas": cont["nota_substitutiva"]},
        ])], ignore_index=True)[["grupo", "categoria_movimento", "linhas", "quantidade", "quantidade_com_sinal"]]
    regras = pd.concat([regras, cont["neutro_por_tipo"].assign(grupo="N por tipo_transacao")
                       .rename(columns={"tipo_transacao": "categoria_movimento"})], ignore_index=True)

    def com_loja(df, col="cnpj"):
        df = df.copy()
        df.insert(df.columns.get_loc(col) + 1, f"loja{col[4:]}", df[col].map(lojas))
        return df

    comp_l = com_loja(comp)
    salvar_excel(C.GOLD_VALIDACAO / "validacao_saldo_estoque.xlsx", [
        ("Resumo", resumo),
        ("Por loja", por_loja),
        ("Hipóteses", hip),
        (f"Top {C.TOP_DIVERGENCIAS} divergências", comp_l[~comp_l["bate"]].head(C.TOP_DIVERGENCIAS)),
        ("Comparação completa", comp_l),
        ("Saldo negativo", com_loja(neg)),
        ("Transferências resumo", res_transf),
        ("Transferências sem par", com_loja(com_loja(transf[transf["situacao"] != "ok"], "cnpj_origem"),
                                            "cnpj_destino")),
        ("Balanços", balanco),
        ("Vendas x relatórios", com_loja(vendas)),
        ("Regras e contagens", regras),
    ])
    salvar_parquet(C.GOLD_VALIDACAO / "parquet" / "validacao_saldo_estoque.parquet", comp_l)

    if pd.isna(acuracia) or acuracia < C.ACURACIA_MINIMA:
        msg = (f"só {acuracia:.2%} dos SKU x loja com saldo batem (mínimo {C.ACURACIA_MINIMA:.0%}); "
               "veja data/gold/validacao_estoque/validacao_saldo_estoque.xlsx")
        if not args.forcar:
            alerta(msg + ". Ciclo de vida não recalculado (para seguir mesmo assim: --forcar)")
            imprimir_premissas()
            return CODIGO_ALERTA
        aviso(msg + ". Seguindo por causa do --forcar")

    # ------------------------------------------------------------------ Etapa 4
    titulo("Etapa 4: ciclo de vida")
    produtos = CV.ler_produtos(con)
    if args.todas_colecoes:
        skus = produtos["cod_produto"]
        escopo = "todas as coleções"
    else:
        colecao = args.colecao.strip() if args.colecao else CV.detectar_colecao_atual(fato_vendas, produtos)
        skus = produtos.loc[produtos["colecao"] == colecao, "cod_produto"]
        escopo = f"coleção {colecao}"
    detalhe(f"Escopo: {escopo} ({len(skus):,} SKUs cadastrados)")

    attr = CV.atributos_modelo(produtos)
    sku_ref = produtos[["cod_produto", "referencia"]]
    dias_cob = CV.dias_janela_cobertura(fato_vendas, skus, data_fim)
    base = mov.groupby("cnpj")["data_movimento"].min().to_dict()
    detalhe(f"Cobertura: venda média sobre {dias_cob} dias até {data_fim:%d/%m/%Y}")

    s = saldo[saldo["cod_produto"].isin(skus)].merge(sku_ref, on="cod_produto", how="left")
    p_loja = CV.preparar_painel(s, "loja")
    p_cons = CV.preparar_painel(s, "consolidado")

    m_sku = CV.metricas(p_loja, ["cnpj", "cod_produto"], data_fim, dias_cob, base)
    p_ref_loja = CV.agregar_painel(p_loja, ["referencia", "cnpj"])
    m_ref_loja = CV.metricas(p_ref_loja, ["referencia", "cnpj"], data_fim, dias_cob, base)
    p_ref = CV.agregar_painel(p_cons, ["referencia"])
    m_ref = CV.metricas(p_ref, ["referencia"], data_fim, dias_cob, base)
    sem_ref = CV.evolucao_semanal(p_ref, ["referencia"])
    sem_ref_loja = CV.evolucao_semanal(p_ref_loja, ["referencia", "cnpj"])

    cols_attr = ["referencia", "produto", "linha", "categoria", "colecao"]
    m_ref = attr.merge(m_ref, on="referencia", how="inner")[cols_attr + list(m_ref.columns[1:])]
    m_ref_loja = com_loja(attr.merge(m_ref_loja, on="referencia", how="inner"))
    m_sku = (produtos[["cod_produto", "referencia", "cor", "tamanho", "ordem_tamanho"]]
             .merge(m_sku, on="cod_produto", how="inner").merge(attr, on="referencia", how="left"))
    m_sku = com_loja(m_sku[cols_attr + ["cod_produto", "cor", "tamanho", "ordem_tamanho"] +
                           [c for c in m_sku.columns if c not in cols_attr + ["cod_produto", "cor", "tamanho",
                                                                              "ordem_tamanho"]]])
    m_sku = m_sku.sort_values(["referencia", "cnpj", "cor", "ordem_tamanho"]).drop(columns="ordem_tamanho")
    m_ref = m_ref.sort_values("vendas_liquidas", ascending=False)
    m_ref_loja = m_ref_loja.sort_values(["referencia", "cnpj"])
    sem_ref = attr[cols_attr[:3]].merge(sem_ref, on="referencia", how="inner")
    sem_ref_loja = com_loja(attr[cols_attr[:3]].merge(sem_ref_loja, on="referencia", how="inner"))

    classes = m_ref["classificacao_ciclo_vida"].value_counts()
    print(f"ciclo de vida ({escopo}): {len(m_ref):,} modelos · "
          + ", ".join(f"{k} {v}" for k, v in classes.items()))

    saidas = {
        "ciclo_vida_produto": m_ref,
        "ciclo_vida_produto_loja": m_ref_loja,
        "ciclo_vida_sku": m_sku,
        "evolucao_estoque_semanal": sem_ref,
        "evolucao_estoque_semanal_loja": sem_ref_loja,
    }
    dic = dicionario(saidas)
    sobre = pd.DataFrame([
        {"item": "escopo", "valor": escopo},
        {"item": "data_referencia", "valor": f"{data_fim:%d/%m/%Y}"},
        {"item": "dias_janela_cobertura", "valor": dias_cob},
        {"item": "gerado_em", "valor": f"{dt.datetime.now():%d/%m/%Y %H:%M}"},
        {"item": "limiar_esgotou_rapido_dias", "valor": C.DIAS_ESGOTOU_RAPIDO},
        {"item": "limiar_parado_dias", "valor": C.DIAS_PARADO},
        {"item": "limiar_novo_dias", "valor": C.DIAS_NOVO},
    ])
    for nome, df in saidas.items():
        abas = [(nome, df)]
        if nome == "ciclo_vida_produto":
            abas += [("Dicionário", dic), ("Sobre", sobre)]
        pasta = C.GOLD_EVOLUCAO if nome.startswith("evolucao_") else C.GOLD_CICLO_VIDA
        salvar_excel(pasta / f"{nome}.xlsx", abas)
        salvar_parquet(pasta / "parquet" / f"{nome}.parquet", df)
    salvar_excel(C.GOLD_CICLO_VIDA / "dicionario_ciclo_vida.xlsx", [("Dicionário", dic), ("Sobre", sobre)])
    print("gravados em data/gold: validacao_estoque/ · ciclo_vida/ · evolucao_estoque/ (Excel + parquet/)")

    imprimir_premissas()
    return 0


def imprimir_premissas():
    if not com_detalhe():
        return
    titulo("Premissas e pontos em aberto")
    fixas = [
        "Sinais: E +, S -, DE -, DS +; N e C sem efeito; reserva (tipo R) sem efeito (estoque/config.py).",
        "Trocas (entrada com natureza TROCA NACIONAL) somam no saldo e abatem das vendas líquidas (como no Microvix e na fato_vendas).",
        "Compras entram no saldo na data_lancamento (data_documento é a emissão da NF do fornecedor); "
        "o resto usa data_documento.",
        "Saldo por CNPJ (depósitos somados); --por-deposito grava a abertura por depósito.",
        "O depósito '2 - Devolvidos (com defeito)' fica fora do saldo (estoque não vendável), igual ao "
        "saldo do Microvix: mandar peça para lá é saída do saldo.",
        "Saldo parte de zero na primeira movimentação; o estoque anterior ao Microvix entra pelo 'Balanço "
        "do item' da implantação, por isso a primeira entrada desses itens fica marcada (entrada_na_implantacao).",
        "Reservas B2C em aberto: o Microvix desconta do saldo, a reconstrução não (regra pedida); elas "
        "aparecem como divergência explicada na validação.",
    ]
    for p in fixas + PREMISSAS:
        print(f" - {p}")


if __name__ == "__main__":
    sys.exit(main())
