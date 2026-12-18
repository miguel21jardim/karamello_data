import pandas as pd
import plotly.express as px
import streamlit as st

import dados
import ui

st.title("Listas da semana")
listas, semanas = dados.listas_semana()
if not semanas:
    st.info("Nenhuma lista gerada ainda. Rode: python crm_listas.py (ou com --simular para testar).")
    st.stop()
sem = st.selectbox("Semana (segunda-feira)", semanas[::-1], format_func=lambda s: pd.Timestamp(s).strftime("%d/%m/%Y"))
l = listas[sem]
f = ui.filtros()
if f["lojas"]:
    l = l[l["loja_carteira"].isin(f["lojas"])]
if "grupo" in l:
    l = l[l["grupo"] != "controle"]
ui.aviso_vazio(l, "Nenhum contato nesta semana para as lojas escolhidas.")

k = st.columns(3)
k[0].metric("Contatos na semana", ui.inteiro(len(l)))
k[1].metric("Listas (vendedoras)", ui.inteiro(l["responsavel"].nunique()))
k[2].metric("Contatos por lista (média)", ui.inteiro(len(l) / max(l["responsavel"].nunique(), 1)))

a, b = st.columns(2)
m = l["motivo_texto"].value_counts().rename_axis("motivo").reset_index(name="contatos")
fig = px.bar(m, x="contatos", y="motivo", orientation="h", title="Motivos do contato",
             color_discrete_sequence=[ui.COR], text=m["contatos"].map(ui.inteiro))
fig.update_traces(textposition="outside", cliponaxis=False)
fig.update_layout(yaxis={"categoryorder": "total ascending"})
a.plotly_chart(ui.layout(fig, legenda=False), width="stretch")
ordem_dias = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado", "Domingo"]
d = l["dia_semana"].value_counts().reindex([x for x in ordem_dias if x in set(l["dia_semana"])], fill_value=0)
fig = px.bar(d.rename_axis("dia").reset_index(name="contatos"), x="dia", y="contatos", title="Contatos por dia",
             color_discrete_sequence=[ui.COR_2])
b.plotly_chart(ui.layout(fig, legenda=False), width="stretch")

st.subheader("Por vendedora")
tab = l.pivot_table(index=["loja_carteira", "responsavel"], columns="motivo_texto", values="cod_cliente",
                    aggfunc="count", fill_value=0)
tab["Total"] = tab.sum(axis=1)
st.dataframe(tab.reset_index().rename(columns={"loja_carteira": "Loja", "responsavel": "Responsável"}),
             hide_index=True, width="stretch")

st.subheader("Contatos")
resp = st.selectbox("Responsável", sorted(l["responsavel"].unique()), index=None, placeholder="Todas")
x = l[l["responsavel"] == resp] if resp else l
cols = {"dia_semana": "Dia", "responsavel": "Responsável", "Cliente": "Cliente", "segmento": "Segmento",
        "motivo_texto": "Motivo", "Última compra": "Última compra", "peca_sugerida": "Peça sugerida"}
ui.tabela(x[[c for c in cols if c in x]].rename(columns=cols))
st.caption("O celular e o link do WhatsApp ficam só no PDF da vendedora e no Excel da loja.")
