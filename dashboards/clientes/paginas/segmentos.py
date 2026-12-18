import plotly.express as px
import streamlit as st

import dados
import ui

st.title("Segmentos")
cli, _, data_ref = ui.base()
c = dados.filtrar_clientes(cli, ui.filtros())
opcoes = [s for s in dados.ORDEM_SEG if s not in ("Sem compra", "Fora do CRM")]
seg = st.segmented_control("Segmento", opcoes, default="VIP", key="seg_escolhido") or "VIP"
s = c[c["segmento"] == seg]
ui.aviso_vazio(s, f"Nenhuma cliente no segmento {seg} com os filtros escolhidos.")

k = st.columns(5)
k[0].metric("Clientes", ui.inteiro(len(s)))
k[1].metric("Com WhatsApp", ui.pct(s["tem_whatsapp"].mean()))
mvx = s[s["compras"] > 0]
k[2].metric("Valor médio (12 meses)", ui.brl(mvx["valor_janela_vip"].mean()) if len(mvx) else "-",
            help="Faturamento líquido por cliente nos últimos 12 meses, no Microvix.")
k[3].metric("Ticket médio", ui.brl(mvx["ticket"].mean()) if len(mvx) else "-")
k[4].metric("Dias sem comprar (mediana)", ui.inteiro(s["dias_sem_compra"].median())
            if s["dias_sem_compra"].notna().any() else "-")

a, b = st.columns(2)


def top(col, titulo, onde):
    x = s[col].dropna().str.split(", ").explode()
    x = x[x != ""].value_counts().head(10).rename_axis(col).reset_index(name="clientes")
    if len(x):
        fig = px.bar(x, x="clientes", y=col, orientation="h", title=titulo, color_discrete_sequence=[ui.COR])
        fig.update_layout(yaxis={"categoryorder": "total ascending"})
        onde.plotly_chart(ui.layout(fig, legenda=False), width="stretch")


top("tamanhos_preferidos", "Tamanhos preferidos", a)
top("categorias_preferidas", "Categorias preferidas", b)

if s["dias_sem_compra"].notna().any():
    fig = px.histogram(s, x="dias_sem_compra", nbins=30, title="Dias desde a última compra",
                       color_discrete_sequence=[ui.COR])
    st.plotly_chart(ui.layout(fig, altura=300, legenda=False), width="stretch")

st.subheader(f"Clientes · {seg}")
busca = st.text_input("Buscar pelo nome ou código", placeholder="ex.: maria ou 12345")
lista = s
if busca:
    t = busca.strip().lower()
    lista = s[s["nome"].fillna("").str.lower().str.contains(t, regex=False)
              | s["cod_cliente"].astype(str).str.contains(t, regex=False)]
cols = {"cod_cliente": "Código", "nome": "Cliente", "loja_carteira": "Loja", "vendedora_carteira": "Vendedora",
        "ultima_compra": "Última compra", "dias_sem_compra": "Dias sem comprar", "compras": "Compras",
        "valor_janela_vip": "Valor 12 meses", "tamanhos_preferidos": "Tamanhos", "categorias_preferidas": "Categorias",
        "tem_whatsapp": "WhatsApp"}
t = lista.sort_values("valor_janela_vip", ascending=False)[list(cols)].rename(columns=cols)
ui.tabela(t.head(2000), {"Última compra": "data", "Valor 12 meses": "brl", "Compras": "int"})
if len(t) > 2000:
    st.caption(f"Mostrando as 2.000 de maior valor, de {ui.inteiro(len(t))}.")
