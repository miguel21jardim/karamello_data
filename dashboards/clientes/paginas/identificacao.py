import plotly.express as px
import streamlit as st

import dados
import ui

st.title("Identificação da cliente nas vendas")
st.caption("Sem a cliente no cupom (código 1 = consumidor final), a compra não entra no CRM. "
           "Esta página mostra onde a identificação precisa melhorar.")
_, vendas, _ = ui.base()
cup = dados.cupons(vendas)
cup = cup[cup["venda"]]
ui.aviso_vazio(cup, "Nenhuma venda no período e lojas escolhidos.")

k = st.columns(3)
k[0].metric("Cupons identificados", ui.pct(cup["identificada"].mean()))
k[1].metric("Faturamento identificado", ui.pct(cup.loc[cup["identificada"], "valor"].sum() / cup["valor"].sum()
                                                  if cup["valor"].sum() else None))
k[2].metric("Cupons no período", ui.inteiro(len(cup)))

g = cup.groupby("loja").agg(cupons=("documento_id", "size"), identificados=("identificada", "sum"),
                            valor=("valor", "sum"))
g["valor_ident"] = cup[cup["identificada"]].groupby("loja")["valor"].sum()
g = g.fillna(0)
g["pct_cupons"] = g["identificados"] / g["cupons"]
g["pct_valor"] = g["valor_ident"] / g["valor"].where(g["valor"] != 0)
g = g.reset_index().sort_values("pct_cupons")
fig = px.bar(g, x="pct_cupons", y="loja", orientation="h", title="% dos cupons com cliente, por loja",
             color_discrete_sequence=[ui.COR], text=g["pct_cupons"].map(ui.pct))
fig.update_traces(textposition="outside", cliponaxis=False)
fig.update_layout(xaxis_tickformat=".0%", xaxis_range=[0, 1.1])
st.plotly_chart(ui.layout(fig, altura=320, legenda=False), width="stretch")

sem = cup.assign(semana=cup["data"].dt.to_period("W-SUN").dt.start_time)
t = sem.groupby(["semana", "loja"])["identificada"].mean().rename("pct").reset_index()
fig = px.line(t, x="semana", y="pct", color="loja", markers=True, title="Evolução semanal (% dos cupons)")
fig.update_layout(yaxis_tickformat=".0%")
st.plotly_chart(ui.layout(fig, altura=380), width="stretch")

tab = g.rename(columns={"loja": "Loja", "cupons": "Cupons", "identificados": "Com cliente",
                        "pct_cupons": "% cupons", "valor": "Faturamento", "pct_valor": "% faturamento"})
ui.tabela(tab[["Loja", "Cupons", "Com cliente", "% cupons", "Faturamento", "% faturamento"]],
          {"% cupons": "pct", "% faturamento": "pct", "Faturamento": "brl", "Cupons": "int", "Com cliente": "int"})
