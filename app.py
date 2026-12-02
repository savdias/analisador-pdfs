from pathlib import Path

import streamlit as st


def pagina_inicial():
    arquivo = Path(__file__).with_name("inicio.md")
    st.markdown(arquivo.read_text(encoding="utf-8"))
    st.page_link(analisador, label="Abrir o analisador", icon=":material/arrow_forward:")


st.set_page_config(
    page_title="Representatividade Feminina no PNLD - Física",
    page_icon="👩‍🔬",
    layout="wide",
)

inicio = st.Page(pagina_inicial, title="Início", icon=":material/home:", default=True)
analisador = st.Page("analisador.py", title="Analisador", icon=":material/search:")
st.navigation([inicio, analisador]).run()
