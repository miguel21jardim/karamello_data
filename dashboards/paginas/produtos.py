import streamlit as st

import dados
import ui

st.title("Performance de produtos")
vendas, estoque = ui.base()
ui.aviso_sem_dados(vendas)
ui.kpis(vendas, estoque)

rank = dados.resumo(vendas, estoque, ["referencia", "produto", "categoria", "subcategoria"])
rank = rank[(rank["pecas"] != 0) | (rank["faturamento"] != 0)]

metrica = st.radio("Ordenar top 15 por", ["Faturamento", "Peças vendidas"], horizontal=True,
                   key="top15_metrica")
if metrica == "Faturamento":
    col, titulo, rotulo = "faturamento", "Top 15 por faturamento (R$)", lambda v: ui.abreviado(v, "R$ ")
else:
    col, titulo, rotulo = "pecas", "Top 15 por peças vendidas", ui.abreviado
st.plotly_chart(ui.barras_h(rank.nlargest(15, col), col, "produto", titulo, rotulo=rotulo),
                width="stretch")

st.subheader("Ranking por referência")
busca = st.text_input("Buscar por referência ou nome", placeholder="ex.: 012127 ou vestido")
if busca:
    t = busca.strip().lower()
    rank = rank[rank["referencia"].str.lower().str.contains(t, regex=False)
                | rank["produto"].fillna("").str.lower().str.contains(t, regex=False)]
st.caption("Clique em uma linha para ver a grade cor × tamanho da referência.")
sel = ui.tabela(rank, ["referencia", "produto", "categoria", "subcategoria", "pecas", "faturamento",
                       "pct_faturamento", "estoque", "sell_through"],
                on_select="rerun", selection_mode="single-row", key="rank_ref")

linhas = sel.selection.rows
if linhas:
    ref = rank.iloc[linhas[0]]
    st.subheader(f"{ref['referencia']} · {ref['produto']}")
    v = vendas[vendas["referencia"] == ref["referencia"]]
    e = estoque[estoque["referencia"] == ref["referencia"]]
    grade = dados.resumo(v, e, ["cor", "tamanho", "ordem_tamanho"])
    ordem = grade.sort_values("ordem_tamanho")["tamanho"].unique().tolist()

    def pivo(col):
        p = grade.pivot_table(index="cor", columns="tamanho", values=col, aggfunc="sum")
        return p.reindex(columns=[t for t in ordem if t in p.columns])

    a, b, c = st.tabs(["Peças vendidas", "Estoque atual", "Sell-through"])
    a.dataframe(pivo("pecas").fillna(0).style.format("{:,.0f}").background_gradient(cmap="Blues", axis=None),
                width="stretch")
    b.dataframe(pivo("estoque").fillna(0).style.format("{:,.0f}").background_gradient(cmap="Oranges", axis=None),
                width="stretch")
    c.dataframe(pivo("sell_through").style.format("{:.0%}", na_rep="-")
                .background_gradient(cmap="Blues", axis=None, vmin=0, vmax=1), width="stretch")
