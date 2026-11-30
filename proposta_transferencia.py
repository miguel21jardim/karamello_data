"""Proposta de transferência entre lojas (pedido T1 v2): Excel + PDF.

Uso (da raiz do repositório, depois do transform.py):
    python proposta_transferencia.py                 # Excel e PDFs em data/gold/transferencias/
    python proposta_transferencia.py --sem-pdf       # só o Excel
    python run_pipeline.py --so transferencias

Parâmetros em transferencias.yaml. Saída (sobrescreve no mesmo dia):
    proposta_transferencia_AAAA-MM-DD.xlsx    Resumo, Proposta, Separação, Sobras, Falta, Ranking, Dados ruins, Notas
    proposta_transferencia_AAAA-MM-DD.pdf     gestão: Resumo, Proposta por SKU, Sobras, Falta sem solução
    separacao_por_loja_AAAA-MM-DD.pdf         operação: lista de separação, uma loja de origem por página
Código de saída: 0 ok · 1 erro · 3 algum critério de aceite automático falhou (os arquivos são gravados).
"""
import argparse
import sys
import time

from transferencias import alocacao as A
from transferencias import base as B
from transferencias import config as C
from transferencias import regras as R
from transferencias import relatorio as REL
from transferencias import saida_excel


def calcular(p: C.Parametros, b: B.Base) -> REL.Entrega:
    jan = R.vendas_na_janela(b.vendas, b.data_ref, p.janela_venda_dias)
    colecao = R.colecao_atual(jan, b.produtos)
    rank_lojas = R.ranking_lojas(jan, b.lojas)
    rank_lojas_col = R.ranking_lojas_por_colecao(jan, b.lojas, b.produtos)
    rank_prod = R.ranking_produtos(jan, b.produtos)
    transito, sem_par = R.pendencias_transferencia(b.transferencias, b.data_ref, p.dias_transito)
    sku = R.estado_sku(b.estoque, transito, sem_par)
    novas = R.referencias_novas(b.entradas, b.produtos, b.data_ref, p.dias_peca_nova)
    envios = R.bloqueios_vai_e_volta(b.transferencias, b.produtos, b.data_ref, p.dias_anti_vai_e_volta)
    estado = R.estado_referencia(sku, b.vendas, b.entradas, b.produtos, b.lojas, rank_lojas, b.data_ref, p, novas)
    peso = jan.groupby("cod_produto")["quantidade"].sum().to_dict()
    res = A.alocar(estado, sku, b.produtos, rank_prod, envios, peso, p)
    return REL.montar(b, p, estado, sku, res, rank_lojas, rank_lojas_col, rank_prod, sem_par, novas, envios,
                      colecao)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--sem-pdf", action="store_true", help="gera só o Excel")
    args = ap.parse_args(argv)
    t0 = time.time()
    p = C.carregar()
    b = B.carregar()
    print(f"Dados até {b.data_ref:%d/%m/%Y} · janela de {p.janela_venda_dias} dias")
    ent = calcular(p, b)
    k = ent.resumo["kpis"].set_index("Indicador")["Valor"]
    print(f"Coleção atual: {ent.colecao_atual}")
    print(f"Proposta: {k['Peças propostas']} peças ({k['Peças propostas · coleção atual']} da coleção atual) · "
          f"{len(ent.proposta)} linhas · {k['Referências movimentadas']} referências")
    print(f"Sobras sem destino: {k['Peças paradas sem destino (aba Sobras)']} peças · "
          f"falta sem solução: {k['Peças em falta sem solução (aba Falta)']} peças")

    saida = p.saida
    xlsx = saida_excel.salvar(ent, saida / f"proposta_transferencia_{ent.data_ref:%Y-%m-%d}.xlsx")
    print(f"Excel: {xlsx}")
    if p.pdf.get("ativo", True) and not args.sem_pdf:
        from transferencias import saida_pdf
        for arq in saida_pdf.gerar(ent, saida, separacao=p.pdf.get("separacao", True)):
            print(f"PDF: {arq}")

    print("\nCritérios de aceite:")
    for c in ent.conferencias.itertuples(index=False):
        print(f"  [{c.Status}] {c.Critério}: {c.Resultado}")
    print(f"\nPronto em {time.time() - t0:.0f}s.")
    return 3 if (ent.conferencias["Status"] == "FALHA").any() else 0


if __name__ == "__main__":
    sys.exit(main())
