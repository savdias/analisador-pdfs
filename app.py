import io
import logging
import re
from functools import partial
from pathlib import Path
from tempfile import TemporaryDirectory

import pandas as pd
import plotly.express as px
import requests
import streamlit as st
from openpyxl.styles import Alignment, Font

from analisepdf import analisar_pdf_para_planilha


LOGGER = logging.getLogger(__name__)
MIME_EXCEL = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
CORES_GRAFICO = ["#5B369A", "#327D76", "#AB5D37", "#7A5794", "#3E608E", "#826526"]
COLUNAS_PAGINA = ("Página", "Página PDF*", "Página PDF")
COLUNAS_PALAVRA = (
    "Palavras-Chave", "Palavra-Chave", "Palavra-chave localizada",
    "Categorias", "Categoria", "Categorias na Página",
)
COLUNAS_CLASSIFICACAO = ("Classificação IA", "Classificação A–E*")
CAMPOS_LIVRO = (
    ("livro", "Nome do Livro ou Coleção"),
    ("editora", "Editora"),
    ("volume", "Volume"),
    ("etapa", "Etapa de ensino"),
    ("ano", "Ano, série ou edição PNLD"),
    ("disciplina", "Disciplina"),
    ("observacao", "Observações gerais"),
)

PALAVRAS_CHAVE_POR_CATEGORIA = {
    "1. Cientistas Históricas (Internacionais)": [
        "Marie Curie", "Curie", "Irène Joliot-Curie", "Joliot-Curie",
        "Lise Meitner", "Meitner", "Emmy Noether", "Noether",
        "Chien-Shiung Wu", "Jocelyn Bell", "Bell Burnell",
        "Vera Rubin", "Henrietta Leavitt", "Henrietta Swan Leavitt",
        "Cecilia Payne", "Cecilia Payne-Gaposchkin",
        "Rosalind Franklin", "Mileva Marić", "Mileva Maric",
        "Hipátia", "Hipatia", "Émilie du Châtelet", "du Châtelet",
        "Maria Goeppert Mayer", "Goeppert Mayer", "Donna Strickland",
        "Andrea Ghez", "Anne L'Huillier", "Katherine Johnson",
        "Mary Jackson", "Dorothy Vaughan", "Valentina Tereshkova",
        "Sally Ride", "Mae Jemison", "Fabiola Gianotti",
        "Ada Lovelace", "Hedy Lamarr", "Annie Jump Cannon",
        "Williamina Fleming", "Antonia Maury", "Maria Mitchell",
        "Caroline Herschel", "Mary Somerville", "Sophie Germain",
        "Laura Bassi", "Marietta Blau", "Ida Noddack", "Marguerite Perey",
        "Hertha Ayrton", "Katharine Burr Blodgett", "Gerty Cori"
    ],
    "2. Cientistas Brasileiras e Contemporâneas": [
        "Sônia Guimarães", "Sonia Guimaraes", "Márcia Barbosa", "Marcia Barbosa",
        "Duília de Mello", "Duilia de Mello", "Elisa Frota-Pessôa", "Elisa Frota Pessoa",
        "Neusa Amato", "Thaisa Storchi Bergmann", "Zélia Ludwig", "Zelia Ludwig",
        "Katemari Rosa", "Jaqueline Mesquita", "Carolina Nemes",
        "Belita Koiller", "Yvonne Mascarenhas", "Débora Peres Menezes",
        "Debora Peres Menezes", "Sabrina Pasterski", "Katie Bouman"
    ],
    "3. Gênero, Equidade e Representatividade": [
        "mulher", "mulheres", "feminina", "feminino", "femininas", "femininos",
        "menina", "meninas", "garota", "garotas", "gênero", "questões de gênero",
        "igualdade de gênero", "equidade de gênero", "desigualdade de gênero",
        "machismo", "sexismo", "patriarcado", "preconceito", "discriminação",
        "empoderamento", "protagonismo feminino", "representatividade",
        "pioneira", "pioneiras", "mulheres na ciência", "mulheres na física",
        "cientistas mulheres", "prêmio nobel", "laureada", "laureadas"
    ],
    "4. Papéis Científicos e Profissionais (Feminino)": [
        "cientista", "cientistas", "pesquisadora", "pesquisadoras",
        "engenheira", "engenheiras", "astrônoma", "astrônomas",
        "astrofísica", "astrofísicas", "astronauta", "cosmonauta",
        "inventora", "inventoras", "professora", "professoras",
        "aluna", "alunas", "estudante", "estudantes", "doutora",
        "autora", "autoras", "coautora", "colaboradora", "diretora",
        "tecnóloga", "programadora", "pilota", "operadora", "técnica"
    ],
    "5. Personagens Femininas Comuns (Exercícios/Exemplos)": [
        "Maria", "Ana", "Joana", "Júlia", "Julia", "Mariana", "Beatriz",
        "Camila", "Fernanda", "Gabriela", "Helena", "Laura", "Letícia",
        "Luísa", "Luisa", "Patrícia", "Paula", "Sofia", "Cláudia",
        "Carla", "Renata", "Simone", "Sandra", "Marta", "Alice",
        "Bianca", "Bruna", "Carolina", "Daniela", "Eduarda", "Flávia",
        "Isabela", "Larissa", "Amanda", "Aline", "Raquel", "Teresa"
    ]
}


LEGENDA_PADRAO = (
    "A - Protagonismo Científico Feminino (biografia, descoberta, teoria ou contribuição relevante de mulher cientista/engenheira)\n"
    "B - Discussão de Gênero ou Representatividade (debate sobre mulheres na ciência, equidade, barreiras históricas ou premiações)\n"
    "C - Presença Figurativa / Cotidiana (mulher ou nome feminino citado apenas como personagem de exercício, exemplo ou ilustração)\n"
    "D - Sem Relação / Falso Positivo (termo meramente gramatical, cor/adjetivo como 'luz clara' ou sem referência a mulheres)\n"
    "E - Ilegível ou Incompleto (trecho truncado ou sem contexto suficiente)"
)


INSTRUCAO_PADRAO = (
    "Você é um pesquisador analisando a representatividade feminina em livros didáticos de Física do Ensino Médio (PNLD). "
    "Analise o trecho fornecido com base na legenda e responda OBRIGATORIAMENTE em uma única linha no formato separado por '|':\n"
    "Letra da Classificação (apenas A, B, C, D ou E) | Categoria Principal (ex: Protagonismo Científico, Questões de Gênero, Personagem de Exercício, Falso Positivo) | "
    "Gênero Textual (ex: Biografia / Boxe Histórico, Exercício / Vestibular, Texto Expositivo, Infográfico / Legenda, Divulgação Científica) | Breve Justificativa"
)


def primeira_coluna(tabela, nomes):
    return next((nome for nome in nomes if nome in tabela.columns), None)


def coluna_de_trechos(tabela):
    coluna = primeira_coluna(
        tabela, ("Trechos Encontrados", "Trecho Encontrado", "trecho retirado do livro"),
    )
    if coluna is not None:
        return coluna
    return next(
        (nome for nome in tabela.columns if str(nome).lower().startswith("trecho")),
        None,
    )


def converter_para_excel(df_resultado, metadados):
    buffer = io.BytesIO()
    col_pagina = primeira_coluna(df_resultado, COLUNAS_PAGINA) or df_resultado.columns[0]
    col_palavra = primeira_coluna(df_resultado, COLUNAS_PALAVRA) or df_resultado.columns[1]
    col_trecho = coluna_de_trechos(df_resultado) or df_resultado.columns[2]

    col_classif_ia = primeira_coluna(df_resultado, COLUNAS_CLASSIFICACAO)
    col_cat_ia = primeira_coluna(df_resultado, ("Categoria Principal IA", "Categoria principal"))
    col_genero_ia = primeira_coluna(df_resultado, (
        "Gênero Textual", "Gêneros Identificados na Página",
        "Gênero Textual do Trecho", "Gênero textual / didático",
    ))
    col_just_ia = primeira_coluna(df_resultado, ("Justificativa IA", "Justificativa curta"))

    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:

        # --- ABA 1: 00_COMECE_AQUI ---
        df_aba1 = pd.DataFrame({
            "Dado do livro": [rotulo for _, rotulo in CAMPOS_LIVRO],
            "Preenchimento": [metadados[campo] for campo, _ in CAMPOS_LIVRO],
        })
        df_aba1.to_excel(writer, index=False, sheet_name='00_COMECE_AQUI')

        # --- ABA 2: 01_REGISTRO_UR ---
        df_aba2 = pd.DataFrame()
        df_aba2["Código da UR"] = df_resultado.get(
            "Código da UR", [f"UR{i + 1}" for i in range(len(df_resultado))],
        )
        df_aba2["Editora"] = metadados["editora"]
        df_aba2["Livro ou coleção"] = metadados["livro"]
        df_aba2["Volume"] = metadados["volume"]
        df_aba2["Etapa de ensino"] = metadados["etapa"]
        df_aba2["Ano ou série"] = metadados["ano"]
        df_aba2["Disciplina"] = metadados["disciplina"]
        df_aba2["Página PDF*"] = df_resultado[col_pagina]
        df_aba2["Página impressa"] = df_resultado.get("Página impressa", "")
        df_aba2["Capítulo / seção"] = df_resultado.get("Capítulo / seção", "")
        df_aba2["Palavra-chave localizada"] = df_resultado[col_palavra]
        df_aba2["trecho retirado do livro"] = df_resultado[col_trecho]
        df_aba2["UC — contexto da ocorrência"] = df_resultado.get(
            "UC — contexto da ocorrência", df_resultado[col_trecho],
        )
        df_aba2["Tipo de ocorrência*"] = df_resultado.get("Tipo de ocorrência*", "")

        df_aba2["Gênero textual / didático"] = df_resultado[col_genero_ia] if col_genero_ia else ""
        df_aba2["Classificação A–E*"] = df_resultado[col_classif_ia] if col_classif_ia else ""
        df_aba2["Categoria principal"] = df_resultado[col_cat_ia] if col_cat_ia else ""
        df_aba2["Justificativa curta"] = df_resultado[col_just_ia] if col_just_ia else ""

        for coluna in ("Há elemento visual?*", "Necessita revisão?*", "Observações"):
            df_aba2[coluna] = df_resultado.get(coluna, "")

        df_aba2.to_excel(writer, index=False, sheet_name='01_REGISTRO_UR')

        # --- ABA 3: 04_QUANTIFICACAO ---
        quant_palavras = df_resultado[col_palavra].value_counts().reset_index()
        quant_palavras.columns = ["Palavra ou expressão", "Contagem lexical no PDF"]
        quant_palavras.to_excel(writer, index=False, sheet_name='04_QUANTIFICACAO')

        # --- ABA 4: 03_RESUMO ---
        if col_classif_ia:
            resumo_cat = df_resultado[col_classif_ia].value_counts().reset_index()
            resumo_cat.columns = ["Classificação / Categoria IA", "Quantidade de URs"]
        else:
            resumo_cat = pd.DataFrame(columns=["Classificação / Categoria IA", "Quantidade de URs"])
        resumo_cat.to_excel(writer, index=False, sheet_name='03_RESUMO')

        # --- ABA 5: 02_PALAVRAS_CHAVE ---
        df_aba5 = df_aba2.groupby("Palavra-chave localizada").agg(
            Quantidade=("Código da UR", "count"),
            Codigos_URs=("Código da UR", lambda x: ", ".join(x))
        ).reset_index()

        df_aba5 = df_aba5.rename(columns={
            "Palavra-chave localizada": "Palavra ou expressão",
            "Codigos_URs": "Código(s) das URs"
        })
        df_aba5.insert(2, "Gerou alguma UR?", "Sim")
        df_aba5["Observações"] = ""
        df_aba5.to_excel(writer, index=False, sheet_name='02_PALAVRAS_CHAVE')

        # Formatação
        for sheet_name in writer.sheets:
            worksheet = writer.sheets[sheet_name]
            for col in worksheet.columns:
                col_letter = col[0].column_letter
                worksheet.column_dimensions[col_letter].width = 35
                for cell in col:
                    cell.alignment = Alignment(wrap_text=True, vertical='top')
            for cell in worksheet[1]:
                cell.font = Font(bold=True)

    return buffer.getvalue()


def dados_do_livro():
    with st.sidebar:
        st.header("Dados do livro")
        st.caption("Estes dados identificam a obra na planilha final.")
        return {
            "livro": st.text_input("Livro ou coleção", placeholder="Título da obra"),
            "editora": st.text_input("Editora"),
            "volume": st.text_input("Volume"),
            "etapa": st.text_input("Etapa de ensino", value="Ensino Médio"),
            "ano": st.text_input("Ano, série ou edição do PNLD"),
            "disciplina": st.text_input("Disciplina", value="Física"),
            "observacao": st.text_area("Observações gerais", placeholder="Opcional"),
        }


def ler_planilha(rotulo, chave):
    arquivo = st.file_uploader(rotulo, type=["xlsx", "xls"], key=chave)
    if arquivo is None:
        return None
    metadados = {}
    try:
        with pd.ExcelFile(arquivo, engine="calamine") as planilha:
            aba = next(
                (nome for nome in ("01_REGISTRO_UR", "Análise Detalhada")
                 if nome in planilha.sheet_names),
                0,
            )
            tabela = pd.read_excel(planilha, sheet_name=aba)
            if aba == "01_REGISTRO_UR" and "00_COMECE_AQUI" in planilha.sheet_names:
                identificacao = pd.read_excel(
                    planilha, sheet_name="00_COMECE_AQUI", dtype=str, keep_default_na=False,
                )
                if {"Dado do livro", "Preenchimento"}.issubset(identificacao.columns):
                    valores = identificacao.set_index("Dado do livro")["Preenchimento"].to_dict()
                    metadados = {campo: valores.get(rotulo, "") for campo, rotulo in CAMPOS_LIVRO}
    except Exception:
        LOGGER.exception("Falha ao ler a planilha enviada")
        st.error("Não foi possível abrir esta planilha. Verifique o arquivo e tente novamente.")
        return None
    if tabela.empty:
        st.info("A planilha está vazia. Envie uma planilha com trechos ou classificações.")
        return None
    return {"nome": arquivo.name, "tabela": tabela, "metadados": metadados}


def tela_extracao():
    painel_pdf, painel_termos = st.columns([5, 7], gap="medium")
    with painel_pdf:
        with st.container(border=True, key="pnld_arquivo"):
            st.subheader("PDF do livro")
            st.caption("Use um PDF com texto selecionável.")
            arquivo = st.file_uploader(
                "PDF do livro", type=["pdf"], key="livro_pdf", label_visibility="collapsed",
            )
            iniciar = st.button(
                "Extrair trechos", type="primary", icon=":material/search:",
                disabled=arquivo is None, width="stretch", key="iniciar_extracao",
            )

    with painel_termos:
        with st.container(border=True, key="pnld_termos"):
            st.subheader("Termos de busca")
            st.caption("Separe os termos por vírgulas. Adicione linhas para criar novos eixos.")
            termos_iniciais = pd.DataFrame(
                [(eixo, ", ".join(termos)) for eixo, termos in PALAVRAS_CHAVE_POR_CATEGORIA.items()],
                columns=["Categoria", "Palavras-chave"],
            )
            termos_editados = st.data_editor(
                termos_iniciais, key="termos_busca", num_rows="dynamic", hide_index=True,
                column_config={
                    "Categoria": st.column_config.TextColumn("Eixo", width="medium", required=True),
                    "Palavras-chave": st.column_config.TextColumn("Palavras-chave", width="large", required=True),
                },
            )

    if iniciar and arquivo is not None:
        dicionario = {}
        for categoria, palavras in termos_editados.dropna().itertuples(index=False, name=None):
            eixo = str(categoria).strip()
            termos = [termo.strip() for termo in str(palavras).split(",") if termo.strip()]
            if eixo and termos:
                dicionario[eixo] = termos
        if not dicionario:
            st.warning("Preencha ao menos um eixo de busca com uma palavra-chave.")
        else:
            processar_pdf(arquivo, dicionario)

    resultado = st.session_state.get("extracao_resultado")
    if resultado:
        with st.container(border=True):
            st.subheader("Trechos extraídos")
            st.caption(f"{resultado['nome']} · {len(resultado['tabela'])} páginas com resultados")
            st.download_button(
                "Baixar planilha bruta", resultado["excel"], resultado["nome_excel"], MIME_EXCEL,
                key="baixar_extracao", icon=":material/download:", on_click="ignore",
            )
            st.caption("Abra Resultados para revisar os trechos ou Categorizar com IA para usar o Ollama.")


def processar_pdf(arquivo, dicionario):
    with st.spinner("Buscando termos no PDF…"):
        try:
            with TemporaryDirectory(prefix="pnld-") as diretorio:
                pdf = Path(diretorio) / "livro.pdf"
                excel = Path(diretorio) / "trechos.xlsx"
                pdf.write_bytes(arquivo.getbuffer())
                analisar_pdf_para_planilha(str(pdf), dicionario, str(excel))
                planilha = excel.read_bytes() if excel.is_file() else None
                tabela = pd.read_excel(io.BytesIO(planilha)) if planilha else None
        except Exception:
            LOGGER.exception("Falha na extração de trechos")
            st.error("Não foi possível processar o PDF. Verifique se o arquivo abre e contém texto pesquisável.")
            return

    if st.session_state.get("categorizacao_resultado", {}).get("da_extracao"):
        st.session_state.pop("categorizacao_resultado")
    if tabela is None or tabela.empty:
        st.session_state.pop("extracao_resultado", None)
        st.info("Nenhum trecho encontrado. Confira os termos de busca e o texto do PDF.")
        return
    st.session_state["extracao_resultado"] = {
        "nome": arquivo.name,
        "tabela": tabela,
        "excel": planilha,
        "nome_excel": f"{Path(arquivo.name).stem}_trechos_representatividade.xlsx",
    }


def tela_categorizacao():
    st.subheader("Categorização com Ollama")
    st.caption("Use a classificação automática como ponto de partida para a revisão dos trechos.")
    origem = st.session_state.get("extracao_resultado")
    usar_extracao = bool(origem) and st.radio(
        "Origem dos trechos", ["Última extração", "Enviar outra planilha"],
        horizontal=True, key="origem_categorizacao",
    ) == "Última extração"
    if not usar_extracao:
        origem = ler_planilha("Planilha com os trechos", "planilha_categorizacao")
    if origem is None:
        return

    tabela = origem["tabela"]
    colunas = tabela.columns.tolist()
    col_trecho = coluna_de_trechos(tabela)
    st.caption(f"{origem['nome']} · {len(tabela)} registros")
    with st.form("configurar_ollama"):
        modelo_col, endereco_col = st.columns([2, 3])
        with modelo_col:
            modelo = st.text_input("Modelo do Ollama", value="llama3.2")
        with endereco_col:
            endereco = st.text_input(
                "Endereço do servidor Ollama", value="http://localhost:11434",
                help="No Streamlit Cloud, localhost se refere ao servidor do aplicativo.",
            )
        coluna = st.selectbox(
            "Coluna que contém os trechos", colunas,
            index=colunas.index(col_trecho) if col_trecho in colunas else 0,
        )
        with st.expander("Critérios e instruções"):
            legenda = st.text_area("Legenda de classificação (A–E)", LEGENDA_PADRAO, height=155)
            instrucoes = st.text_area("Instruções para a IA", INSTRUCAO_PADRAO, height=145)
        classificar = st.form_submit_button("Classificar trechos", type="primary", icon=":material/auto_awesome:")

    if classificar:
        if not modelo.strip() or not endereco.strip().startswith(("http://", "https://")):
            st.warning("Informe o modelo e um endereço do Ollama válido.")
            return
        categorizado = classificar_trechos(tabela, coluna, modelo.strip(), endereco.strip(), legenda, instrucoes)
        if categorizado is not None:
            st.session_state["categorizacao_resultado"] = {
                "nome": origem["nome"], "tabela": categorizado, "da_extracao": usar_extracao,
                "metadados": origem.get("metadados", {}),
            }
            erros = int(categorizado["Classificação IA"].eq("Erro").sum())
            if erros:
                st.warning(f"{erros} registros ficaram com erro de classificação. Confira em Resultados.")
            else:
                st.success("Categorização concluída. Abra Resultados para revisar e exportar.")


def classificar_trechos(tabela, coluna, modelo, endereco, legenda, instrucoes):
    endpoint = f"{endereco.rstrip('/')}/api/generate"
    cabecalhos = {
        "ngrok-skip-browser-warning": "true",
        "User-Agent": "Mozilla/5.0",
        "Content-Type": "application/json",
    }
    progresso = st.progress(0, text="Conectando ao Ollama…")
    resultados = []
    with requests.Session() as sessao:
        for numero, trecho in enumerate(tabela[coluna], start=1):
            prompt = f'{instrucoes}\n\nLegenda:\n{legenda}\n\nTrecho:\n"{trecho}"'
            payload = {"model": modelo, "prompt": prompt, "stream": False}
            try:
                resposta = sessao.post(endpoint, json=payload, headers=cabecalhos, timeout=60)
                resposta.raise_for_status()
                conteudo = resposta.json().get("response", "").strip()
            except (requests.RequestException, ValueError, AttributeError) as erro:
                if numero == 1:
                    LOGGER.warning("Falha inicial na categorização: %s", type(erro).__name__)
                    progresso.empty()
                    st.error("O Ollama não respondeu à primeira consulta. Confira o endereço e o modelo.")
                    return None
                resultados.append(("Erro", "Erro", "Erro", "Falha na consulta ao Ollama."))
            else:
                partes = [parte.strip() for parte in conteudo.split("|")]
                letra = re.search(r"\b([A-E])\b", partes[0].upper())
                classe = letra.group(1) if letra else "E"
                if len(partes) >= 4:
                    resultados.append((classe, partes[1], partes[2], partes[3]))
                elif len(partes) == 2:
                    resultados.append((classe, "Geral", "Texto Didático", partes[1]))
                else:
                    resultados.append(("E", "Geral", "Texto Didático", conteudo))
            progresso.progress(numero / len(tabela), text=f"Classificando registro {numero} de {len(tabela)}…")
    progresso.empty()
    saida = tabela.copy()
    saida[["Classificação IA", "Categoria Principal IA", "Gênero Textual", "Justificativa IA"]] = resultados
    return saida


def mostrar_grafico(tabela):
    colunas = tabela.columns.tolist()
    padrao = primeira_coluna(tabela, (*COLUNAS_CLASSIFICACAO, "Categorias na Página", "Categoria"))
    campo, tipo = st.columns([3, 4], gap="medium")
    with campo:
        grupo = st.selectbox("Agrupar por", colunas, index=colunas.index(padrao) if padrao in colunas else 0)
    with tipo:
        formato = st.radio("Tipo de gráfico", ["Barras", "Pizza", "Funil"], horizontal=True)
    contagem = tabela[grupo].astype("string").value_counts().rename_axis("Grupo").reset_index(name="Registros")
    if contagem.empty:
        st.info("Escolha uma coluna preenchida para gerar o gráfico.")
        return
    estilo = {"color_discrete_sequence": CORES_GRAFICO}
    if formato == "Pizza":
        figura = px.pie(contagem, values="Registros", names="Grupo", **estilo)
    elif formato == "Funil":
        figura = px.funnel(contagem, x="Registros", y="Grupo", color="Grupo", **estilo)
    else:
        figura = px.bar(contagem, x="Registros", y="Grupo", color="Grupo", **estilo)
        figura.update_yaxes(categoryorder="total ascending", title=None)
    figura.update_layout(margin=dict(l=10, r=20, t=18, b=12), showlegend=formato == "Pizza")
    st.plotly_chart(figura, width="stretch")


def tela_resultados(metadados):
    fontes = {
        "Categorização com IA": st.session_state.get("categorizacao_resultado"),
        "Extração do PDF": st.session_state.get("extracao_resultado"),
    }
    opcoes = [rotulo for rotulo, resultado in fontes.items() if resultado]
    opcoes.append("Enviar planilha")
    origem = st.radio("Origem dos resultados", opcoes, horizontal=True) if len(opcoes) > 1 else opcoes[0]
    resultado = fontes.get(origem)
    if origem == "Enviar planilha":
        resultado = ler_planilha("Planilha para revisar ou visualizar", "planilha_resultados")
    if resultado is None:
        return

    tabela = resultado["tabela"]
    col_pagina = primeira_coluna(tabela, COLUNAS_PAGINA)
    col_trecho = coluna_de_trechos(tabela)
    metadados_origem = resultado.get("metadados", {})
    metadados_exportacao = {
        campo: valor.strip() or metadados_origem.get(campo, "")
        for campo, valor in metadados.items()
    }

    with st.container(border=True):
        st.subheader("Resumo")
        if origem != "Enviar planilha":
            st.caption(resultado["nome"])
        registros_col, paginas_col, exportar_col = st.columns([2, 2, 3], vertical_alignment="center")
        with registros_col:
            st.metric("Registros", len(tabela))
        with paginas_col:
            if col_pagina is not None:
                st.metric("Páginas do PDF", tabela[col_pagina].nunique())
        with exportar_col:
            if len(tabela.columns) >= 3:
                st.download_button(
                    "Baixar planilha final",
                    data=partial(converter_para_excel, tabela, metadados_exportacao),
                    file_name="Analise_Representatividade_Feminina_PNLD.xlsx",
                    mime=MIME_EXCEL, key="baixar_final", icon=":material/download:",
                    width="stretch", type="primary", on_click="ignore",
                    help="Arquivo Excel com cinco abas e os dados da obra.",
                )
                if not metadados_exportacao["livro"]:
                    st.caption("Identifique a obra em Dados do livro na barra lateral.")
            else:
                st.caption("Para exportar, envie uma planilha com página, palavra-chave e trecho.")

    st.subheader("Revisão dos registros")
    col_palavra = primeira_coluna(tabela, COLUNAS_PALAVRA)
    col_classificacao = primeira_coluna(tabela, COLUNAS_CLASSIFICACAO)
    ordem = list(dict.fromkeys(
        coluna for coluna in (col_pagina, col_palavra, col_trecho, col_classificacao, *tabela.columns)
        if coluna is not None
    ))
    tabela_config = {}
    if col_pagina is not None:
        tabela_config[col_pagina] = st.column_config.Column("Página do PDF", width="small")
    if col_trecho is not None:
        tabela_config[col_trecho] = st.column_config.TextColumn("Trecho encontrado", width="large")
        st.caption("Selecione uma linha para ler o trecho completo.")
    selecao = st.dataframe(
        tabela[ordem], hide_index=True, column_config=tabela_config,
        on_select="rerun", selection_mode="single-row", key=f"registros_{origem}",
    )
    if col_trecho is not None and selecao.selection.rows:
        posicao = selecao.selection.rows[0]
        if posicao < len(tabela):
            with st.container(border=True):
                linha = tabela.iloc[posicao]
                st.subheader("Trecho selecionado")
                if col_pagina is not None and pd.notna(linha[col_pagina]):
                    st.caption(f"Página {linha[col_pagina]} do PDF")
                st.text(str(linha[col_trecho]))

    with st.expander("Gráficos"):
        mostrar_grafico(tabela)


def main():
    st.set_page_config(
        page_title="Mulheres na Física no PNLD",
        page_icon="📚",
        layout="wide",
    )
    st.html("""
        <style>
            .stMainBlockContainer { max-width: 82rem; padding-top: 3.5rem; }
            .pnld-hero {
                border: 1px solid #d9cbe9;
                border-radius: 1rem;
                padding: clamp(1.25rem, 4vw, 2.8rem);
                color: #24183a;
                background:
                    radial-gradient(circle at 97% 22%, #cdb9eb70 0 11%, transparent 11.2%),
                    radial-gradient(circle at 97% 22%, transparent 0 17%, #d7c6efaa 17.2% 18%, transparent 18.2%),
                    linear-gradient(105deg, #f5effb, #e9dcf8);
            }
            .pnld-hero h1 {
                color: #24183a;
                padding: 0;
                margin: 0 0 .55rem;
                font-size: clamp(1.7rem, 3.8vw, 3rem);
                letter-spacing: -.035em;
                line-height: 1.13;
            }
            .pnld-hero p {
                margin: 0;
                color: #4e3b65;
                max-width: 38rem;
                font-size: 1.02rem;
            }
            @media (max-width: 640px) {
                .stMainBlockContainer { padding-top: 3.25rem; padding-inline: 1rem; }
                .pnld-hero { background: linear-gradient(110deg, #f5effb, #e9dcf8); }
            }
        </style>
        <section class="pnld-hero" aria-labelledby="pnld-titulo">
            <h1 id="pnld-titulo">Mulheres na Física no PNLD</h1>
            <p>Localize menções a mulheres nos livros didáticos de Física,
            revise os trechos e exporte os registros da pesquisa.</p>
        </section>
    """)
    metadados = dados_do_livro()
    extrair, categorizar, resultados = st.tabs(["Extrair trechos", "Categorizar com IA", "Resultados"])
    with extrair:
        tela_extracao()
    with categorizar:
        tela_categorizacao()
    with resultados:
        tela_resultados(metadados)


if __name__ == "__main__":
    main()
