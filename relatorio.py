import streamlit as st
import pandas as pd
import io

st.set_page_config(page_title="Relatório de Movimentação", layout="centered")
st.title("📦 Relatório de Movimentação")

st.markdown("""
<style>
.stButton>button {background-color: #4CAF50; color: white; font-weight: bold;}
.stFileUploader {margin-bottom: 1em;}
</style>
""", unsafe_allow_html=True)

uploaded_file = st.file_uploader("Faça upload do arquivo Excel", type=["xlsx"])

if uploaded_file:
    df = pd.read_excel(uploaded_file)
    df.columns = df.columns.str.strip().str.upper()

    destinos = df['DESTINO'].astype(str).str.upper().unique().tolist()
    destino = st.selectbox("Selecione o destino", sorted(destinos))
    datas = df['DATA'].astype(str).str[:10].unique().tolist()
    data = st.selectbox("Selecione a data (opcional)", ["(Ignorar)"] + sorted(datas))

    if st.button("Gerar Relatório"):
        df_filtrado = df[df['DESTINO'].astype(str).str.upper() == destino]
        if data != "(Ignorar)":
            df_filtrado = df_filtrado[df_filtrado['DATA'].astype(str).str[:10] == data]
        df_filtrado = df_filtrado[df_filtrado['IMEI'].notna()]
        df_filtrado['GRUPO'] = df_filtrado['MODELO'] + " " + df_filtrado['CAPACIDADE']
        grupos = df_filtrado.groupby('GRUPO')
        saida = []
        for nome, grupo in grupos:
            imeis = grupo['IMEI'].astype(str).tolist()
            saida.append("================================")
            saida.append(f"MODELO: {nome}")
            saida.append(f"QTD: {len(imeis)}")
            saida.append("IMEIs:")
            for imei in imeis:
                saida.append(imei)
            saida.append("================================\n")
        if not saida:
            st.warning("⚠ Nenhum resultado encontrado.")
        else:
            relatorio = "\n".join(saida)
            st.success("Relatório gerado com sucesso!")
            st.text_area("Relatório:", relatorio, height=300)
            relatorio_bytes = relatorio.encode("utf-8")
            st.download_button(
                label="Baixar relatório em TXT",
                data=relatorio_bytes,
                file_name="relatorio_movimentacao.txt",
                mime="text/plain"
            )
else:
    st.info("Faça upload de um arquivo Excel para começar.")