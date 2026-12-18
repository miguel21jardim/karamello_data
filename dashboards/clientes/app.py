"""Dashboard de clientes (CRM) da Karamello. Separado do dashboard de produtos: um dashboard por assunto.

Abrir: dashboards\abrir_clientes.bat  (ou: streamlit run dashboards/clientes/app.py --server.port 8502)
Este arquivo monta os filtros globais da barra lateral e a navegação; cada página fica em paginas/.
Lê data/gold/crm (python crm_clientes.py e, para a página Listas, python crm_listas.py) e data/curated.
"""
import streamlit as st

import dados

st.set_page_config(page_title="Karamello · Clientes", page_icon="👥", layout="wide")

try:
    clientes, vendas, data_ref = dados.carregar()
except dados.SemDados as e:
    st.error(str(e))
    st.stop()

st.session_state.setdefault("filtros_versao", 0)


def _restaurar_filtros():
    st.session_state["filtros_versao"] += 1


with st.sidebar:
    st.header("Filtros")
    st.button("Restaurar filtros", on_click=_restaurar_filtros, icon=":material/restart_alt:",
              help="Volta ao período completo e a todas as lojas.")
    v = st.session_state["filtros_versao"]
    d_min, d_max = vendas["data"].min().date(), data_ref.date()
    periodo = st.date_input("Período das vendas", value=(d_min, d_max), min_value=d_min, max_value=d_max,
                            format="DD/MM/YYYY", key=f"f_periodo_{v}",
                            help="Vale para Identificação e Recompra. Segmentos e carteiras são a foto atual.")
    if not isinstance(periodo, (tuple, list)) or len(periodo) < 2:
        periodo = (periodo[0] if periodo else d_min, d_max)
    sel_loja = st.multiselect("Loja", sorted(vendas["loja"].dropna().unique()), placeholder="Todas",
                              key=f"f_loja_{v}",
                              help="Nas páginas de clientes, a loja é a da carteira (ou a que ela mais compra).")
    st.session_state["filtros"] = {"periodo": periodo, "lojas": sel_loja}

    st.divider()
    st.caption(f"Vendas até {d_max:%d/%m/%Y}. Segmentos e carteiras da última rodada do crm_clientes.py. "
               "Vendas por cliente no Microvix só desde jul/2026.")
    if st.button("Recarregar dados", help="Lê de novo os arquivos (depois de rodar o pipeline ou o CRM)."):
        st.cache_data.clear()
        st.rerun()

pg = st.navigation([
    st.Page("paginas/visao_geral.py", title="Visão geral", icon="🏠", default=True),
    st.Page("paginas/segmentos.py", title="Segmentos", icon="🧭"),
    st.Page("paginas/identificacao.py", title="Identificação", icon="🪪"),
    st.Page("paginas/recompra.py", title="Recompra", icon="🔁"),
    st.Page("paginas/carteiras.py", title="Carteiras", icon="👩‍💼"),
    st.Page("paginas/listas.py", title="Listas da semana", icon="📲"),
])
pg.run()
