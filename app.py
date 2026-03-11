import streamlit as st
import pdfplumber
import re
import pandas as pd
from io import BytesIO

st.title("📊 Consolidador de Relatórios de Vibração")

uploaded_files = st.file_uploader(
    "Selecione os PDFs",
    type="pdf",
    accept_multiple_files=True
)

if uploaded_files:

    dados = []

    for arquivo in uploaded_files:
        data_coleta = None
        equipamento_analisado = None

        with pdfplumber.open(arquivo) as pdf:
            for pagina in pdf.pages:
                texto = pagina.extract_text()

                if texto:

                    # Extrair data
                    if not data_coleta:
                        match_data = re.search(r"\d{2}/\d{2}/\d{4}", texto)
                        if match_data:
                            data_coleta = match_data.group()

                    # Extrair Equipamento
                    if not equipamento_analisado:
                        match_equip = re.search(r"Equipamento Analisado:\s*(.*)", texto)
                        if match_equip:
                            equipamento_analisado = match_equip.group(1).strip()

                    linhas = texto.split("\n")

                    for linha in linhas:
                        if linha.startswith("MÁQUINA"):

                            if "SEM TAG" in linha:
                                padrao = r"(MÁQUINA \d+)\s+SEM TAG\s+(.*?)\s+(\d+)\s+(\S+)\s+([\d,]+)"
                                match = re.search(padrao, linha)

                                if match:
                                    dados.append([
                                        match.group(1),
                                        "N/A",
                                        equipamento_analisado,
                                        match.group(2),
                                        match.group(3),
                                        match.group(4),
                                        match.group(5),
                                        data_coleta,
                                        arquivo.name
                                    ])
                            else:
                                padrao = r"(MÁQUINA \d+)\s+(\S+)\s+(.*?)\s+(\d+)\s+(\S+)\s+([\d,]+)"
                                match = re.search(padrao, linha)

                                if match:
                                    dados.append([
                                        match.group(1),
                                        match.group(2),
                                        equipamento_analisado,
                                        match.group(3),
                                        match.group(4),
                                        match.group(5),
                                        match.group(6),
                                        data_coleta,
                                        arquivo.name
                                    ])

    df = pd.DataFrame(dados, columns=[
        "MÁQUINA",
        "TAG",
        "EQUIPAMENTO ANALISADO",
        "DESCRIÇÃO",
        "POTÊNCIA (KW)",
        "UNIDADE",
        "VALOR",
        "DATA COLETA",
        "ARQUIVO ORIGEM"
    ])

    st.dataframe(df)

    # Gerar Excel
    output = BytesIO()
    df.to_excel(output, index=False, engine='openpyxl')
    output.seek(0)

    st.download_button(
        label="📥 Baixar Excel Consolidado",
        data=output,
        file_name="Consolidado_Vibracao.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
