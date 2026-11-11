import plotly.express as px
import streamlit as st

import dados
import ui

st.title("Categorias e subcategorias")
vendas, estoque = ui.base()
ui.aviso_sem_dados(vendas)
ui.kpis(vendas, estoque)

r = dados.resumo(vendas, estoque, ["categoria", "subcategoria"])
pos = r[r["faturamento"] > 0]

esq, dir_ = st.columns([3, 2])
with esq:
    fig = px.treemap(pos, path=[px.Constant("Total"), "categoria", "subcategoria"], values="faturamento",
                     color="sell_through", color_continuous_scale=ui.ESCALA, range_color=(0, 1),
                     title="Faturamento (tamanho) e sell-through (cor)")
    fig.update_traces(hovertemplate="<b>%{label}</b><br>Faturamento: R$ %{value:,.0f}"
                                    "<br>Sell-through: %{color:.0%}<extra></extra>",
                      texttemplate="%{label}<br>%{percentRoot:.0%}")
    fig.update_layout(margin={"l": 10, "r": 10, "t": 50, "b": 10}, separators=",.", height=480,
                      coloraxis_colorbar={"title": "Sell-through", "tickformat": ".0%"})
    st.plotly_chart(fig, width="stretch")
with dir_:
    cat = dados.resumo(vendas, estoque, "categoria")
    st.plotly_chart(ui.venda_vs_estoque(cat, "categoria", "Mix de venda vs estoque",
                                        cat["categoria"].tolist()), width="stretch")

st.subheader("Evolução semanal do faturamento")
escolha = st.selectbox("Categoria", ["Todas"] + sorted(vendas["categoria"].dropna().unique()))
v = vendas if escolha == "Todas" else vendas[vendas["categoria"] == escolha]
sem = (v.assign(semana=v["data"].dt.to_period("W-SUN").dt.start_time)
       .groupby("semana", as_index=False)["valor_liquido"].sum())
fig = px.bar(sem, x="semana", y="valor_liquido", color_discrete_sequence=[ui.COR_VENDA])
fig.update_traces(hovertemplate="Semana de %{x|%d/%m}<br>R$ %{y:,.0f}<extra></extra>", marker_cornerradius=4)
fig.update_layout(xaxis_title=None, yaxis_title="Faturamento (R$)", separators=",.", height=320,
                  margin={"l": 10, "r": 10, "t": 20, "b": 10}, xaxis_tickformat="%d/%m")
st.plotly_chart(fig, width="stretch")

st.subheader("Tabela")
nivel = st.radio("Nível", ["Categoria", "Categoria + subcategoria"], horizontal=True)
if nivel == "Categoria":
    ui.tabela(cat, ["categoria", "pecas", "pct_pecas", "faturamento", "pct_faturamento", "estoque", "sell_through"])
else:
    ui.tabela(r, ["categoria", "subcategoria", "pecas", "pct_pecas", "faturamento", "pct_faturamento",
                  "estoque", "sell_through"])
