"""Peças visuais do dashboard de clientes (mesmo padrão do dashboard de produtos: dashboards/ui.py)."""
import plotly.express as px
import streamlit as st

import dados

COR = "#2a78d6"          # azul, igual ao de vendas do dashboard de produtos
COR_2 = "#eb6834"        # laranja, para a segunda série
CORES_SEG = {"VIP": "#0d366b", "Nova": "#3987e5", "Ativa": "#86b6ef", "Em risco": "#eb6834",
             "Inativa": "#f2a37f", "Adormecida": "#c9c9c9", "Revendedora": "#7a5ea8", "Sem compra": "#e6e6e6",
             "Fora do CRM": "#9e9e9e"}


def brl(v):
    return "R$ " + f"{v:,.0f}".replace(",", ".")


def inteiro(v):
    return f"{v:,.0f}".replace(",", ".")


def pct(v):
    return "-" if v is None or v != v else f"{v:.1%}".replace(".", ",")


def filtros():
    return st.session_state["filtros"]


def base():
    """(clientes, vendas no período e loja escolhidos, data_ref)."""
    cli, v, data_ref = dados.carregar()
    return cli, dados.filtrar_vendas(v, filtros()), data_ref


def layout(fig, altura=380, legenda=True):
    fig.update_layout(height=altura, margin={"l": 10, "r": 10, "t": 50, "b": 10}, separators=",.",
                      legend_title=None, xaxis_title=None, yaxis_title=None,
                      legend={"orientation": "h", "y": 1.0, "yanchor": "bottom", "x": 1, "xanchor": "right"}
                      if legenda else None, showlegend=legenda)
    fig.update_traces(marker_cornerradius=4, selector={"type": "bar"})
    return fig


def barras_segmento(df, x, y, titulo, cor=None, texto=None):
    """Barras horizontais por segmento, na ordem do CRM."""
    fig = px.bar(df, x=x, y=y, orientation="h", title=titulo, color=cor or y,
                 color_discrete_map=CORES_SEG, text=texto,
                 category_orders={y: dados.ORDEM_SEG})
    fig.update_traces(textposition="outside", cliponaxis=False)
    return layout(fig, altura=max(300, 34 * df[y].nunique() + 90), legenda=False)


def tabela(df, formatos=None, **kw):
    """st.dataframe com moeda/percentual formatados. formatos: coluna -> 'brl' | 'pct' | 'int' | 'data'."""
    cfg = {}
    for c, f in (formatos or {}).items():
        if f == "brl":
            cfg[c] = st.column_config.NumberColumn(c, format="R$ %.2f")
        elif f == "pct":
            cfg[c] = st.column_config.NumberColumn(c, format="percent")
        elif f == "int":
            cfg[c] = st.column_config.NumberColumn(c, format="localized")
        elif f == "data":
            cfg[c] = st.column_config.DateColumn(c, format="DD/MM/YYYY")
    return st.dataframe(df, column_config=cfg, hide_index=True, width="stretch", **kw)


def aviso_vazio(df, msg="Nada para mostrar com os filtros escolhidos."):
    if df is None or len(df) == 0:
        st.info(msg)
        st.stop()
