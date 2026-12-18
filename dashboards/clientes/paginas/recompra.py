import pandas as pd
import plotly.express as px
import streamlit as st

import dados
import ui

st.title("Recompra")
st.caption("Clientes identificadas que compraram no período (sem consumidor final, funcionárias e coringas). "
           "O Microvix só tem a cliente na venda desde jul/2026: \"nova\" é quem não tinha compra antes nem no "
           "Microvix nem no Alterdata.")
cli, vendas, _ = ui.base()
cup = dados.cupons(vendas)
cup = cup[cup["venda"] & cup["identificada"]]
fora = set(cli.loc[cli["motivo_fora"].notna(), "cod_cliente"])
cup = cup[~cup["cod_cliente"].isin(fora)]
ui.aviso_vazio(cup, "Nenhuma compra identificada no período e lojas escolhidos.")

ini = pd.Timestamp(ui.filtros()["periodo"][0])
info = cli.set_index("cod_cliente")[["primeira_compra", "ult_compra_alterdata"]]
porc = cup.groupby("cod_cliente").agg(cupons=("documento_id", "size"), valor=("valor", "sum"),
                                     primeira_no_periodo=("data", "min"))
porc = porc.join(info, how="left")
porc["nova"] = (porc["primeira_compra"] >= ini) & porc["ult_compra_alterdata"].isna()

k = st.columns(4)
k[0].metric("Clientes que compraram", ui.inteiro(len(porc)))
k[1].metric("Novas", ui.pct(porc["nova"].mean()), help="Primeira compra dentro do período.")
k[2].metric("Compraram 2+ vezes no período", ui.pct((porc["cupons"] >= 2).mean()))
k[3].metric("Compras por cliente", f"{porc['cupons'].mean():.2f}".replace(".", ","))

freq = porc["cupons"].clip(upper=5).map(lambda n: "5 ou mais" if n >= 5 else str(int(n)))
f = freq.value_counts().reindex(["1", "2", "3", "4", "5 ou mais"], fill_value=0).rename_axis("compras")
f = f.reset_index(name="clientes")
f["valor"] = porc.groupby(freq)["valor"].sum().reindex(f["compras"]).values
f["pct_valor"] = f["valor"] / f["valor"].sum()
a, b = st.columns(2)
fig = px.bar(f, x="compras", y="clientes", title="Clientes por número de compras no período",
             color_discrete_sequence=[ui.COR], text=f["clientes"].map(ui.inteiro))
a.plotly_chart(ui.layout(fig, legenda=False), width="stretch")
fig = px.bar(f, x="compras", y="pct_valor", title="% do faturamento identificado",
             color_discrete_sequence=[ui.COR_2], text=f["pct_valor"].map(ui.pct))
fig.update_layout(yaxis_tickformat=".0%")
b.plotly_chart(ui.layout(fig, legenda=False), width="stretch")

m = cup.assign(mes=cup["data"].dt.to_period("M").dt.start_time).merge(
    porc[["primeira_compra", "ult_compra_alterdata"]], left_on="cod_cliente", right_index=True, how="left")
m["tipo"] = (m["primeira_compra"].dt.to_period("M").dt.start_time == m["mes"]) & m["ult_compra_alterdata"].isna()
mes = m.drop_duplicates(["mes", "cod_cliente"]).groupby(["mes", "tipo"]).size().rename("clientes").reset_index()
mes["tipo"] = mes["tipo"].map({True: "Nova no mês", False: "Já era cliente"})
fig = px.bar(mes, x="mes", y="clientes", color="tipo", title="Clientes que compraram em cada mês",
             color_discrete_map={"Nova no mês": ui.COR, "Já era cliente": "#0d366b"})
fig.update_xaxes(tickformat="%b/%y", dtick="M1")
st.plotly_chart(ui.layout(fig), width="stretch")
