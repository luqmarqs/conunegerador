# app.py
import streamlit as st
import pandas as pd
from io import BytesIO
from gerador3 import baixar_dados

st.set_page_config(page_title="Inscrições – Congresso da UNE", layout="wide")
st.title("📊 Relatório de Inscrições – Congresso da UNE")

@st.cache_data
def carregar_dados():
    return pd.DataFrame(baixar_dados())

@st.cache_data
def converter_para_excel(dados):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        dados.to_excel(writer, index=False)
    output.seek(0)
    return output

# Carregar e renomear colunas
df = carregar_dados()
renomear = {
    "estado_nome": "Estado",
    "cidade_nome": "Cidade",
    "instituicao_nome": "Instituição",
    "modalidade_nome": "Modalidade",
    "tipo_nome": "Tipo",
    "status_nome": "Status",
    "multicampi": "Multicampi"
}
df = df.rename(columns=renomear)

# Botão de download no topo
st.download_button(
    label="📥 Baixar planilha Excel",
    data=converter_para_excel(df),
    file_name="inscricoes_completas.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

st.markdown("### 🔎 Filtros interativos")

# Filtros automáticos para colunas categóricas
filtro = df.copy()
with st.expander("Clique para aplicar filtros por coluna"):
    for col in df.select_dtypes(include="object").columns:
        opcoes = df[col].dropna().unique()
        selecionados = st.multiselect(f"{col}:", sorted(opcoes), key=col)
        if selecionados:
            filtro = filtro[filtro[col].isin(selecionados)]

st.markdown(f"**Total de inscrições exibidas:** {filtro.shape[0]}")
st.dataframe(filtro, use_container_width=True)

# Botão extra de download da filtragem atual, no fim (opcional)
st.download_button(
    label="📁 Baixar dados filtrados",
    data=converter_para_excel(filtro),
    file_name="inscricoes_filtradas.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)
