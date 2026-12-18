import plotly.express as px
import streamlit as st

import dados
import ui

st.title("Carteiras das vendedoras")
st.caption("A cliente fica com a vendedora que mais vendeu para ela em 12 meses. E-commerce, revendedoras e "
           "clientes só com histórico no Alterdata ficam na carteira da loja. Regras no crm.yaml.")
cli, _, _ = ui.base()
c = dados.filtrar_clientes(cli[cli["tipo_carteira"].notna()], ui.filtros(), col_loja="loja_carteira")
ui.aviso_vazio(c)

v = c[c["tipo_carteira"] == "Vendedora"]
k = st.columns(4)
k[0].metric("Vendedoras com carteira", ui.inteiro(v["vendedora_carteira"].nunique()))
k[1].metric("Clientes com vendedora", ui.inteiro(len(v)))
k[2].metric("Na carteira da loja", ui.inteiro((c["tipo_carteira"] == "Loja").sum()))
k[3].metric("Sem loja definida", ui.inteiro((c["tipo_carteira"] == "Sem loja").sum()),
            help="Cadastro antigo com loja MATRIZ ou vazia e sem compra no Microvix.")

if len(v):
    t = v.groupby(["loja_carteira", "vendedora_carteira", "segmento"], observed=True).size()
    t = t.rename("clientes").reset_index()
    t["dona"] = t["vendedora_carteira"] + " (" + t["loja_carteira"].str.replace(r"^\d+ - ", "", regex=True) + ")"
    fig = px.bar(t, x="clientes", y="dona", color="segmento", orientation="h",
                 color_discrete_map=ui.CORES_SEG, category_orders={"segmento": dados.ORDEM_SEG},
                 title="Tamanho da carteira por vendedora")
    fig.update_layout(yaxis={"categoryorder": "total ascending"})
    st.plotly_chart(ui.layout(fig, altura=max(360, 24 * t["dona"].nunique() + 100)), width="stretch")

dono = c["vendedora_carteira"].fillna("(" + c["tipo_carteira"].str.lower() + ")")
tab = c.assign(Carteira=dono, Loja=c["loja_carteira"].fillna("(sem loja)")).pivot_table(
    index=["Loja", "Carteira"], columns="segmento", values="cod_cliente", aggfunc="count", fill_value=0,
    observed=True)
tab["Total"] = tab.sum(axis=1)
tab["Com WhatsApp"] = c.assign(Carteira=dono, Loja=c["loja_carteira"].fillna("(sem loja)")).groupby(
    ["Loja", "Carteira"])["tem_whatsapp"].sum()
st.subheader("Carteiras por loja")
st.dataframe(tab.reset_index(), hide_index=True, width="stretch")

st.subheader("Clientes de uma carteira")
opcoes = sorted(dono.unique())
escolha = st.selectbox("Carteira", opcoes, index=None, placeholder="Escolha a vendedora ou a carteira da loja")
if escolha:
    x = c[dono == escolha]
    cols = {"cod_cliente": "Código", "nome": "Cliente", "segmento": "Segmento", "loja_carteira": "Loja",
            "ultima_compra": "Última compra", "valor_janela_vip": "Valor 12 meses",
            "tamanhos_preferidos": "Tamanhos", "categorias_preferidas": "Categorias", "tem_whatsapp": "WhatsApp",
            "motivo_carteira": "Por que está aqui"}
    t = x.sort_values(["segmento", "valor_janela_vip"], ascending=[True, False])[list(cols)].rename(columns=cols)
    t["Segmento"] = t["Segmento"].astype(str)
    ui.tabela(t.head(3000), {"Última compra": "data", "Valor 12 meses": "brl"})
