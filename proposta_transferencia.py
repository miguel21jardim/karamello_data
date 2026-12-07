"""Proposta de transferência (pedido T1 v3.1): Loja → Loja e Matriz → Lojas, em Excel + dois PDFs.

Uso (da raiz do repositório, depois do transform.py):
    python proposta_transferencia.py                         # Excel e PDFs em data/gold/transferencias/
    python proposta_transferencia.py --sem-pdf               # só o Excel
    python proposta_transferencia.py --matriz-estoque-real   # Matriz → Lojas sem considerar o Loja → Loja (M5)
    python proposta_transferencia.py --detalhe               # + todos os critérios de aceite (sem isso, só os FALHA)
    python run_pipeline.py --so transferencias

Parâmetros em transferencias.yaml. Saída (sobrescreve no mesmo dia):
    proposta_transferencia_AAAA-MM-DD.xlsx   os dois relatórios, separados por aba, + Dados ruins e Notas
    transferencia_lojas_AAAA-MM-DD.pdf       Loja → Loja: Resumo, Proposta, separação por loja de origem
    transferencia_matriz_AAAA-MM-DD.pdf      Matriz → Lojas: Resumo, Proposta, separação por loja de destino
Código de saída: 0 ok · 1 erro · 3 alerta: algum critério de aceite automático falhou ou o PDF não pôde ser
gerado (o Excel é gravado mesmo assim).
"""
import argparse
import sys
import time
from pathlib import Path

import pandas as pd

from transferencias import alocacao as A
from transferencias import base as B
from transferencias import config as C
from transferencias import regras as R
from transferencias import relatorio as REL
from caminhos import relativo
from log_etapa import CODIGO_ALERTA, alerta, ativar_detalhe, detalhe
from transferencias import saida_excel


def calcular(p: C.Parametros, b: B.Base, estoque_real: bool | None = None) -> REL.Entrega:
    estoque_real = p.matriz_sobre_estoque_real if estoque_real is None else estoque_real
    jan = R.vendas_na_janela(b.vendas, b.data_ref, p.janela_venda_dias)
    colecao = R.colecao_atual(jan, b.produtos)
    rank_lojas = R.ranking_lojas(jan, b.lojas)
    rank_lojas_col = R.ranking_lojas_por_colecao(jan, b.lojas, b.produtos)
    rank_prod = R.ranking_produtos(jan, b.produtos)
    transito, sem_par = R.pendencias_transferencia(b.transferencias, b.data_ref, p.dias_transito)
    sku = R.estado_sku(b.estoque, transito, sem_par)
    novas = R.referencias_novas(b.entradas, b.produtos, b.data_ref, p.dias_peca_nova)
    recem = R.recem_recebidas(b.entradas, b.produtos, b.lojas, b.data_ref, p.dias_recem_recebida)
    envios = R.bloqueios_vai_e_volta(b.transferencias, b.produtos, b.data_ref, p.dias_anti_vai_e_volta)
    t = R.tabela_sku(sku, jan, b.produtos, b.lojas, rank_lojas, novas, recem)
    r1 = A.alocar_entre_lojas(t, envios, p)
    r2 = A.alocar_matriz(t, envios, p, base=None if estoque_real else r1.depois)
    return REL.montar(b, p, t, sku, r1, r2, rank_lojas, rank_lojas_col, rank_prod, sem_par, novas, envios,
                      colecao, estoque_real)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--sem-pdf", action="store_true", help="gera só o Excel")
    ap.add_argument("--matriz-estoque-real", action="store_true",
                    help="calcula o Matriz → Lojas só sobre o estoque real (quando o Loja → Loja não for aprovado)")
    ap.add_argument("--saida", type=Path, help="pasta de saída (padrão: pasta_saida do transferencias.yaml)")
    ap.add_argument("--detalhe", action="store_true", help="lista todos os critérios de aceite")
    args = ap.parse_args(argv)
    ativar_detalhe(args.detalhe)
    for f in (sys.stdout, sys.stderr):           # console do Windows (cp1252) não tem a seta "→"
        if hasattr(f, "reconfigure"):
            f.reconfigure(errors="replace")
    t0 = time.time()
    p = C.carregar()
    b = B.carregar()
    ent = calcular(p, b, True if args.matriz_estoque_real else None)
    print(f"dados até {b.data_ref:%d/%m/%Y} · janela de {p.janela_venda_dias} dias · coleção {ent.colecao_atual}")
    for rel in (ent.lojas, ent.matriz):
        print(f"{rel.titulo}: {rel.pecas} peças · {len(rel.proposta)} linhas · "
              f"{rel.proposta['Referência'].nunique()} referências")

    saida = args.saida or p.saida
    xlsx = saida_excel.salvar(ent, saida / f"proposta_transferencia_{ent.data_ref:%Y-%m-%d}.xlsx")
    print(f"gravado: {relativo(xlsx)}")
    alertas = []
    if p.pdf.get("ativo", True) and not args.sem_pdf:
        from transferencias import saida_pdf
        try:
            for arq in saida_pdf.gerar(ent, saida):
                print(f"gravado: {relativo(arq)}")
        except Exception as e:      # sem LibreOffice, PDF aberto num leitor etc.: o Excel já está gravado
            alertas.append(f"PDF não gerado ({e})")

    todas = pd.concat([ent.lojas.conferencias.assign(R=ent.lojas.titulo),
                       ent.matriz.conferencias.assign(R=ent.matriz.titulo),
                       ent.conferencias.assign(R="Os dois")], ignore_index=True)
    contagem = todas["Status"].value_counts()
    print("critérios de aceite: " + ", ".join(f"{k} {v}" for k, v in contagem.items()))
    for c in todas.itertuples(index=False):
        linha = f"  [{c.Status}] {c.R} · {c.Critério}: {c.Resultado}"
        if c.Status != "FALHA":       # OK, EXPLICAR e PENDENTE ficam na aba Notas (e no --detalhe)
            detalhe(linha)
        else:
            print(linha)
    detalhe(f"Pronto em {time.time() - t0:.0f}s.")
    if (todas["Status"] == "FALHA").any():
        alertas.append(f"{int(contagem.get('FALHA', 0))} critério(s) de aceite com FALHA (aba Notas)")
    for a in alertas:
        alerta(a)
    return CODIGO_ALERTA if alertas else 0


if __name__ == "__main__":
    sys.exit(main())
