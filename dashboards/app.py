"""Dashboard de performance de produto da Karamello.

Abrir: dashboards\abrir_dashboard.bat  (ou: streamlit run dashboards/app.py)
Este arquivo monta os filtros globais da barra lateral e a navegação; cada página fica em paginas/.
"""
import datetime as dt

import streamlit as st

import dados

st.set_page_config(page_title="Karamello · Produtos", page_icon="📊", layout="wide")

vendas, estoque, colecoes = dados.carregar()
atual = dados.colecao_atual(colecoes)

# ---------------- filtros globais ----------------
# As keys dos filtros levam um número de versão: "Restaurar filtros" soma 1 e todos os widgets
# são recriados com os valores padrão (que dependem dos dados, por isso não são fixados aqui).
st.session_state.setdefault("filtros_versao", 0)


def _restaurar_filtros():
    st.session_state["filtros_versao"] += 1


with st.sidebar:
    st.header("Filtros")
    st.button("Restaurar filtros", on_click=_restaurar_filtros, icon=":material/restart_alt:",
              help="Volta à coleção atual, ao período completo e limpa loja, categoria e subcategoria.")
    v = st.session_state["filtros_versao"]

    sel_col = st.multiselect("Coleção", colecoes["colecao"].tolist(), default=[atual] if atual else [],
                             key=f"f_colecao_{v}",
                             help="Começa na coleção atual: a mais nova que vendeu nos últimos 30 dias. "
                                  "Vazio = todas.")

    # o período padrão é tudo o que a seleção já vendeu
    v_col = vendas[vendas["colecao"].isin(sel_col)] if sel_col else vendas
    d_min = (v_col["data"].min() if len(v_col) else vendas["data"].min()).date()
    d_max = vendas["data"].max().date()
    periodo = st.date_input("Período", value=(d_min, d_max), min_value=vendas["data"].min().date(),
                            max_value=d_max, format="DD/MM/YYYY",
                            key=f"f_periodo_{v}_{d_min}")  # d_min na key: período volta ao padrão ao trocar a coleção
    if not isinstance(periodo, (tuple, list)) or len(periodo) < 2:
        periodo = (periodo[0] if periodo else d_min, d_max)  # enquanto o usuário escolhe a data final

    sel_loja = st.multiselect("Loja", sorted(vendas["loja"].dropna().unique()), placeholder="Todas",
                              key=f"f_loja_{v}")
    sel_cat = st.multiselect("Categoria", sorted(vendas["categoria"].dropna().unique()), placeholder="Todas",
                             key=f"f_categoria_{v}")
    subs = vendas[vendas["categoria"].isin(sel_cat)] if sel_cat else vendas
    sel_sub = st.multiselect("Subcategoria", sorted(subs["subcategoria"].dropna().unique()), placeholder="Todas",
                             key=f"f_subcategoria_{v}_{'|'.join(sel_cat)}")  # zera ao trocar a categoria

    st.session_state["filtros"] = {"colecoes": sel_col, "periodo": periodo, "lojas": sel_loja,
                                   "categorias": sel_cat, "subcategorias": sel_sub}

    st.divider()
    st.caption(f"Vendas até {d_max:%d/%m/%Y}. Estoque = foto da última carga.")
    if periodo[0] > d_min:
        st.warning("O período começa depois da primeira venda da seleção: o sell-through fica subestimado, "
                   "porque compara só parte das vendas com o estoque inteiro.", icon="⚠️")
    if st.button("Recarregar dados", help="Lê de novo o data/curated (depois de rodar o pipeline)."):
        st.cache_data.clear()
        st.rerun()

# ---------------- páginas ----------------
pg = st.navigation([
    st.Page("paginas/produtos.py", title="Produtos", icon="👗", default=True),
    st.Page("paginas/tamanhos.py", title="Tamanhos", icon="📏"),
    st.Page("paginas/categorias.py", title="Categorias", icon="🗂️"),
    st.Page("paginas/cores.py", title="Cores", icon="🎨"),
])
pg.run()
