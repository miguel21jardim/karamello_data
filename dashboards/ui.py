"""Peças visuais reaproveitadas pelas páginas: KPIs, tabela formatada e gráficos padrão."""
import plotly.express as px
import streamlit as st

import dados

COR_VENDA = "#2a78d6"    # azul: vendas
COR_ESTOQUE = "#eb6834"  # laranja: estoque
ESCALA = ["#cde2fb", "#86b6ef", "#3987e5", "#1c5cab", "#0d366b"]  # sequencial (azul)

ROTULOS = {
    "pecas": "Peças vendidas", "faturamento": "Faturamento (R$)", "pct_pecas": "% peças",
    "pct_faturamento": "% faturamento", "estoque": "Estoque atual", "pct_estoque": "% estoque",
    "sell_through": "Sell-through", "referencia": "Referência", "produto": "Produto",
    "categoria": "Categoria", "subcategoria": "Subcategoria", "cor": "Cor", "familia_cor": "Família de cor",
    "tamanho": "Tamanho", "colecao": "Coleção", "loja": "Loja",
}


def brl(v):
    return "R$ " + f"{v:,.0f}".replace(",", ".")


def inteiro(v):
    return f"{v:,.0f}".replace(",", ".")


def abreviado(v, prefixo=""):
    """Número resumido em português: 10345 -> '10,3 mil', 2500000 -> '2,5 mi'."""
    for limite, sufixo in ((1e9, " bi"), (1e6, " mi"), (1e3, " mil")):
        if abs(v) >= limite:
            return f"{prefixo}{v / limite:.1f}".replace(".", ",") + sufixo
    return f"{prefixo}{v:.0f}"


def pct(v):
    return "-" if v is None else f"{v:.1%}".replace(".", ",")


def filtros():
    """Filtros escolhidos na barra lateral (montados no app.py)."""
    return st.session_state["filtros"]


def base():
    """Vendas (com filtro de período) e estoque (foto atual), já filtrados."""
    vendas, estoque, _ = dados.carregar()
    f = filtros()
    return dados.filtrar(vendas, f), dados.filtrar(estoque, f, com_data=False)


def kpis(vendas, estoque):
    c = st.columns(5)
    c[0].metric("Faturamento líquido", brl(vendas["valor_liquido"].sum()))
    c[1].metric("Peças vendidas", inteiro(vendas["quantidade"].sum()))
    c[2].metric("Referências vendidas", inteiro(vendas.loc[vendas["quantidade"] > 0, "referencia"].nunique()))
    c[3].metric("Estoque atual (peças)", inteiro(estoque["estoque"].sum()))
    c[4].metric("Sell-through", pct(dados.sell_through_total(vendas, estoque)),
                help="Vendido no período ÷ (vendido no período + estoque atual).")


def tabela(df, colunas, **kw):
    """st.dataframe com rótulos em português e números formatados."""
    cfg = {}
    for c in colunas:
        rot = ROTULOS.get(c, c)
        if c in ("faturamento",):
            cfg[c] = st.column_config.NumberColumn(rot, format="localized")
        elif c in ("pecas", "estoque"):
            cfg[c] = st.column_config.NumberColumn(rot, format="localized")
        elif c.startswith("pct_"):
            cfg[c] = st.column_config.NumberColumn(rot, format="percent")
        elif c == "sell_through":
            cfg[c] = st.column_config.ProgressColumn(rot, format="percent", min_value=0, max_value=1)
        else:
            cfg[c] = st.column_config.TextColumn(rot)
    return st.dataframe(df[colunas], column_config=cfg, hide_index=True, width="stretch", **kw)


def barras_h(df, x, y, titulo, cor=COR_VENDA, formato=",.0f", rotulo=None):
    """Barras horizontais com o maior no topo. `rotulo`: função valor -> texto exibido ao lado de cada barra."""
    texto = df[x].map(rotulo) if rotulo else None
    fig = px.bar(df, x=x, y=y, orientation="h", title=titulo, labels=ROTULOS,
                 color_discrete_sequence=[cor], text=texto)
    if rotulo:
        fig.update_traces(textposition="outside", cliponaxis=False)
        fig.update_xaxes(range=[0, df[x].max() * 1.15])
    fig.update_layout(yaxis={"categoryorder": "total ascending", "title": None}, xaxis_title=None,
                      height=max(320, 26 * len(df) + 80), margin={"l": 10, "r": 10, "t": 50, "b": 10},
                      separators=",.", bargap=0.25)
    fig.update_traces(hovertemplate="%{y}<br>%{x:" + formato + "}<extra></extra>",
                      marker_cornerradius=4)
    return fig


def venda_vs_estoque(df, eixo, titulo, ordem=None):
    """Barras agrupadas: % da venda vs % do estoque por item do eixo."""
    longo = df.melt(id_vars=[eixo], value_vars=["pct_pecas", "pct_estoque"], var_name="medida", value_name="pct")
    longo["medida"] = longo["medida"].map({"pct_pecas": "% da venda", "pct_estoque": "% do estoque"})
    fig = px.bar(longo, x=eixo, y="pct", color="medida", barmode="group", title=titulo, labels=ROTULOS,
                 color_discrete_map={"% da venda": COR_VENDA, "% do estoque": COR_ESTOQUE},
                 category_orders={eixo: ordem} if ordem else None)
    fig.update_layout(yaxis_tickformat=".0%", yaxis_title=None, xaxis_title=None, legend_title=None,
                      legend={"orientation": "h", "y": 1.0, "yanchor": "bottom", "x": 1, "xanchor": "right"},
                      separators=",.",
                      margin={"l": 10, "r": 10, "t": 70, "b": 10}, bargap=0.2, bargroupgap=0.08)
    fig.update_traces(hovertemplate="%{x}<br>%{y:.1%}<extra>%{fullData.name}</extra>", marker_cornerradius=4)
    return fig


def aviso_sem_dados(vendas):
    if vendas.empty:
        st.info("Nenhuma venda com os filtros escolhidos.")
        st.stop()
