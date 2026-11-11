import streamlit as st

import dados
import ui

st.title("Análise de tamanhos")
st.caption("Compara quanto cada tamanho pesa na venda com quanto pesa no estoque. "
           "Venda acima do estoque = tamanho que pode faltar; estoque acima da venda = sobra de grade.")
vendas, estoque = ui.base()
ui.aviso_sem_dados(vendas)

# letras e números não se misturam na mesma grade
grupos = vendas.groupby("grupo_tamanho")["quantidade"].sum().sort_values(ascending=False).index.tolist()
grupo = st.segmented_control("Grade", grupos, default=grupos[0])
if not grupo:
    st.stop()
v = vendas[vendas["grupo_tamanho"] == grupo]
e = estoque[estoque["grupo_tamanho"] == grupo]

r = dados.resumo(v, e, ["tamanho", "ordem_tamanho"]).sort_values("ordem_tamanho")
ordem = r["tamanho"].tolist()
st.plotly_chart(ui.venda_vs_estoque(r, "tamanho", f"Mix de venda vs estoque · {grupo}", ordem), width="stretch")
ui.tabela(r, ["tamanho", "pecas", "pct_pecas", "faturamento", "estoque", "pct_estoque", "sell_through"])

# ---------- grade por categoria/subcategoria ----------
st.subheader("Grade de venda por categoria")
nivel = st.radio("Quebrar por", ["categoria", "subcategoria"], horizontal=True, format_func=ui.ROTULOS.get)
medida = st.radio("Mostrar", ["% da venda", "% do estoque", "Sell-through"], horizontal=True)

g = dados.resumo(v, e, [nivel, "tamanho"])
if medida == "Sell-through":
    p = g.pivot_table(index=nivel, columns="tamanho", values="sell_through")
    fmt = "{:.0%}"
else:
    col = "pecas" if medida == "% da venda" else "estoque"
    p = g.pivot_table(index=nivel, columns="tamanho", values=col, aggfunc="sum").fillna(0)
    p = p[p.sum(axis=1) > 0]
    p = p.div(p.sum(axis=1), axis=0)  # % dentro da linha: soma 100% por categoria
    fmt = "{:.0%}"
p = p.reindex(columns=[t for t in ordem if t in p.columns])
st.caption("Cada linha soma 100%: é a grade ideal sugerida pela venda." if medida == "% da venda" else
           "Cada linha soma 100%: é como o estoque está distribuído hoje." if medida == "% do estoque" else
           "Sell-through de cada tamanho dentro da categoria.")
st.dataframe(p.style.format(fmt, na_rep="-").background_gradient(cmap="Blues", axis=None), width="stretch")
