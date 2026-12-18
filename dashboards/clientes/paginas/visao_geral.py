import plotly.express as px
import streamlit as st

import dados
import ui

st.title("Clientes · visão geral")
cli, vendas, data_ref = ui.base()
f = ui.filtros()
c = dados.filtrar_clientes(cli, f)
crm = c[~c["segmento"].isin(["Fora do CRM", "Sem compra"])]
ativas = crm[crm["segmento"].isin(["VIP", "Nova", "Ativa"])]
cup = dados.cupons(vendas)
cup = cup[cup["venda"]]
compradoras = c[c["compras"] > 0]

k = st.columns(5)
k[0].metric("Clientes no CRM", ui.inteiro(len(crm)),
            help="Com alguma compra (Microvix ou Alterdata), fora consumidor final, funcionárias, coringas e opt-out.")
k[1].metric("Ativas (até 180 dias)", ui.inteiro(len(ativas)), help="VIP, Nova e Ativa.")
k[2].metric("VIP", ui.inteiro((crm["segmento"] == "VIP").sum()))
k[3].metric("Vendas com cliente identificada", ui.pct(cup["identificada"].mean() if len(cup) else None),
            help="% dos cupons do período com cliente (código diferente de 1 = consumidor final).")
k[4].metric("Compraram 2+ vezes", ui.pct(compradoras["recorrente"].mean() if len(compradoras) else None),
            help="Entre as clientes com compra no Microvix (desde jul/2026).")

esq, dir_ = st.columns([2, 3])
seg = crm.groupby("segmento", observed=True).size().rename("clientes").reset_index()
seg["texto"] = seg["clientes"].map(ui.inteiro)
esq.plotly_chart(ui.barras_segmento(seg, "clientes", "segmento", "Clientes por segmento", texto="texto"),
                 width="stretch")

com_loja = crm.assign(loja=crm["loja_principal"].fillna("(só Alterdata)"))
tab = com_loja.pivot_table(index="loja", columns="segmento", values="cod_cliente", aggfunc="count",
                           fill_value=0, observed=True)
fig = px.bar(tab.reset_index().melt(id_vars="loja", var_name="segmento", value_name="clientes"),
             x="loja", y="clientes", color="segmento", color_discrete_map=ui.CORES_SEG,
             category_orders={"segmento": dados.ORDEM_SEG}, title="Segmentos por loja (loja onde mais compra)")
dir_.plotly_chart(ui.layout(fig), width="stretch")

st.subheader("Clientes por segmento e loja")
tab["Total"] = tab.sum(axis=1)
st.dataframe(tab.reset_index(), hide_index=True, width="stretch")
st.caption("Clientes só com histórico no Alterdata não têm loja de compra no Microvix e aparecem como "
           "\"(só Alterdata)\". A página Carteiras mostra a loja do cadastro delas.")
