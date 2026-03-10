import streamlit as st
import pdfplumber
import re
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="Consolidador de Relatórios de Vibração", layout="wide")
st.title("📊 Consolidador de Relatórios de Vibração")

uploaded_files = st.file_uploader(
    "Selecione os PDFs",
    type="pdf",
    accept_multiple_files=True
)

def extrair_data(texto):
    match = re.search(r"\b\d{2}/\d{2}/\d{4}\b", texto)
    return match.group(0) if match else None

def extrair_equipamento(texto):
    match = re.search(r"Equipamento Analisado:\s*(.+)", texto, re.IGNORECASE)
    return match.group(1).strip() if match else None

def extrair_gut(texto):
    """
    Tenta localizar o valor do GUT no texto.
    Exemplos esperados no PDF:
    - GxUxT
      Urgência
      8
    - GUT 8
    - GxUxT 8
    """
    texto_limpo = re.sub(r"[ \t]+", " ", texto)

    padroes = [
        r"GxUxT[\s\S]{0,80}?(\d{1,3})",
        r"GUT[\s\S]{0,40}?(\d{1,3})",
        r"Urg[êe]ncia[\s\S]{0,40}?(\d{1,3})"
    ]

    for padrao in padroes:
        match = re.search(padrao, texto_limpo, re.IGNORECASE)
        if match:
            return match.group(1)

    return None

def normalizar_linha(linha):
    return re.sub(r"\s+", " ", linha).strip()

def processar_linha_maquina(linha, equipamento_analisado, data_coleta, gut, nome_arquivo):
    linha = normalizar_linha(linha)

    padrao_sem_tag = re.compile(
        r"^(MÁQUINA\s+\d+)\s+SEM TAG\s+(.*?)\s+(\d+)\s+(\S+)\s+([\d.,]+)$",
        re.IGNORECASE
    )

    padrao_com_tag = re.compile(
        r"^(MÁQUINA\s+\d+)\s+(\S+)\s+(.*?)\s+(\d+)\s+(\S+)\s+([\d.,]+)$",
        re.IGNORECASE
    )

    match = padrao_sem_tag.search(linha)
    if match:
        return {
            "MÁQUINA": match.group(1),
            "TAG": "N/A",
            "EQUIPAMENTO ANALISADO": equipamento_analisado,
            "DESCRIÇÃO": match.group(2).strip(),
            "POTÊNCIA (KW)": match.group(3),
            "UNIDADE": match.group(4),
            "VALOR": match.group(5).replace(".", "").replace(",", "."),
            "DATA COLETA": data_coleta,
            "GUT": gut,
            "ARQUIVO ORIGEM": nome_arquivo
        }

    match = padrao_com_tag.search(linha)
    if match:
        return {
            "MÁQUINA": match.group(1),
            "TAG": match.group(2),
            "EQUIPAMENTO ANALISADO": equipamento_analisado,
            "DESCRIÇÃO": match.group(3).strip(),
            "POTÊNCIA (KW)": match.group(4),
            "UNIDADE": match.group(5),
            "VALOR": match.group(6).replace(".", "").replace(",", "."),
            "DATA COLETA": data_coleta,
            "GUT": gut,
            "ARQUIVO ORIGEM": nome_arquivo
        }

    return None

if uploaded_files:
    dados = []
    erros = []

    for arquivo in uploaded_files:
        data_coleta = None
        equipamento_analisado = None
        gut = None

        try:
            with pdfplumber.open(arquivo) as pdf:
                for numero_pagina, pagina in enumerate(pdf.pages, start=1):
                    texto = pagina.extract_text()

                    if not texto:
                        continue

                    if not data_coleta:
                        data_coleta = extrair_data(texto)

                    if not equipamento_analisado:
                        equipamento_analisado = extrair_equipamento(texto)

                    if not gut:
                        gut = extrair_gut(texto)

                    linhas = texto.split("\n")

                    for linha in linhas:
                        linha = normalizar_linha(linha)

                        if linha.upper().startswith("MÁQUINA"):
                            registro = processar_linha_maquina(
                                linha,
                                equipamento_analisado,
                                data_coleta,
                                gut,
                                arquivo.name
                            )

                            if registro:
                                dados.append(registro)
                            else:
                                erros.append({
                                    "ARQUIVO": arquivo.name,
                                    "PÁGINA": numero_pagina,
                                    "LINHA": linha,
                                    "ERRO": "Linha MÁQUINA não reconhecida pelo padrão"
                                })

        except Exception as e:
            erros.append({
                "ARQUIVO": arquivo.name,
                "PÁGINA": "-",
                "LINHA": "-",
                "ERRO": str(e)
            })

    if dados:
        df = pd.DataFrame(dados)

        df["VALOR"] = pd.to_numeric(df["VALOR"], errors="coerce")
        df["GUT"] = pd.to_numeric(df["GUT"], errors="coerce")

        st.subheader("Dados consolidados")
        st.dataframe(df, use_container_width=True)

        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Consolidado")

            if erros:
                df_erros = pd.DataFrame(erros)
                df_erros.to_excel(writer, index=False, sheet_name="Erros")

        output.seek(0)

        st.download_button(
            label="📥 Baixar Excel Consolidado",
            data=output,
            file_name="Consolidado_Vibracao.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    else:
        st.warning("Nenhum dado válido foi extraído dos PDFs enviados.")

    if erros:
        with st.expander("Ver inconsistências encontradas"):
            st.dataframe(pd.DataFrame(erros), use_container_width=True)
