import plotly.express as px
import streamlit as st

import dados
import ui

st.title("Análise de cores")
vendas, estoque = ui.base()
ui.aviso_sem_dados(vendas)

nivel = st.segmented_control("Nível de cor", ["familia_cor", "cor"], default="familia_cor",
                             format_func=ui.ROTULOS.get)
if not nivel:
    st.stop()
if nivel == "cor":
    familias = st.multiselect("Filtrar famílias", sorted(vendas["familia_cor"].unique()), placeholder="Todas")
    if familias:
        vendas = vendas[vendas["familia_cor"].isin(familias)]
        estoque = estoque[estoque["familia_cor"].isin(familias)]
    ui.aviso_sem_dados(vendas)

r = dados.resumo(vendas, estoque, nivel)
pos = r[r["faturamento"] > 0]

esq, dir_ = st.columns(2)
esq.plotly_chart(ui.barras_h(pos.head(20), "faturamento", nivel, "Faturamento (R$) · top 20"), width="stretch")
st_ = pos[pos["pecas"] >= 5].sort_values("sell_through", ascending=False).head(20)
dir_.plotly_chart(ui.barras_h(st_, "sell_through", nivel, "Sell-through · top 20 (mín. 5 peças)", formato=".0%")
                  .update_layout(xaxis_tickformat=".0%"), width="stretch")

ui.tabela(r, [nivel, "pecas", "pct_pecas", "faturamento", "pct_faturamento", "estoque", "pct_estoque",
              "sell_through"])

# ---------- cruzamento categoria/subcategoria × cor ----------
st.subheader("Categoria × cor")
c1, c2 = st.columns(2)
linha = c1.radio("Linhas", ["categoria", "subcategoria"], horizontal=True, format_func=ui.ROTULOS.get)
medida = c2.radio("Valor", ["faturamento", "pecas", "sell_through"], horizontal=True, format_func=ui.ROTULOS.get)

x = dados.resumo(vendas, estoque, [linha, nivel])
top = pos[nivel].head(15).tolist()  # colunas: as cores que mais faturam
x = x[x[nivel].isin(top)]
p = x.pivot_table(index=linha, columns=nivel, values=medida, aggfunc="sum" if medida != "sell_through" else "mean")
p = p.reindex(columns=top)
p = p.loc[x.groupby(linha)["faturamento"].sum().sort_values(ascending=False).index]
p = p[p.notna().any(axis=1)]

fmt = ".0%" if medida == "sell_through" else ",.0f"
fig = px.imshow(p, color_continuous_scale=ui.ESCALA, aspect="auto", text_auto=fmt,
                labels={"color": ui.ROTULOS[medida], "x": "", "y": ""})
fig.update_traces(hovertemplate="%{y} · %{x}<br>" + ui.ROTULOS[medida] + ": %{z:" + fmt + "}<extra></extra>")
fig.update_layout(height=max(320, 32 * len(p) + 120), margin={"l": 10, "r": 10, "t": 20, "b": 10},
                  separators=",.", xaxis_side="top",
                  coloraxis_colorbar={"tickformat": fmt, "title": None})
st.plotly_chart(fig, width="stretch")
st.caption("Colunas: as 15 cores/famílias que mais faturam na seleção. Célula vazia = sem venda nem estoque.")

with st.expander("Tabela detalhada: categoria, subcategoria e cor"):
    d = dados.resumo(vendas, estoque, ["categoria", "subcategoria", "familia_cor", "cor"])
    ui.tabela(d, ["categoria", "subcategoria", "familia_cor", "cor", "pecas", "faturamento", "pct_faturamento",
                  "estoque", "sell_through"])
