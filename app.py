import os
from pathlib import Path

import streamlit as st
from dotenv import load_dotenv
from openpyxl import load_workbook
from PIL import Image

from langchain_community.document_loaders import PyPDFLoader
from langchain_core.documents import Document
from langchain_text_splitters import RecursiveCharacterTextSplitter
from langchain_chroma import Chroma
from langchain_groq import ChatGroq
from langchain_huggingface import HuggingFaceEmbeddings


# -----------------------------------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent
PASTA_DOCUMENTOS = BASE_DIR / "documents"
PASTA_ASSETS = BASE_DIR / "assets"
AVATAR_ESTRELA = PASTA_ASSETS / "estrela.png"
ICONE_PAGINA = PASTA_ASSETS / "icon.png"
LINK_RECEITA = "https://www.gov.br/receitafederal/pt-br"
LINK_MEI_PDF = (
    "https://www8.receita.fazenda.gov.br/SimplesNacional/"
    "Arquivos/manual/perguntaomei.pdf"
)

st.set_page_config(
    page_title="MEI e Receita Federal",
    page_icon=Image.open(ICONE_PAGINA) if ICONE_PAGINA.is_file() else None,
    layout="wide"
)

load_dotenv(BASE_DIR / ".env")


# -----------------------------------------------------------------------------------------------------
def obter_chave_api():
    try:
        chave = st.secrets.get("GROQ_API_KEY")
        if chave:
            return chave
    except Exception:
        pass
    return os.getenv("GROQ_API_KEY")


GROQ_API_KEY = obter_chave_api()

if not GROQ_API_KEY:
    st.error(
        "A chave GROQ_API_KEY não foi encontrada. "
        "Configure-a no arquivo .env ou nas Secrets do Streamlit Cloud."
    )
    st.stop()


# -----------------------------------------------------------------------------------------------------
st.markdown(
    """
    <style>
    :root {
        --linho: #f5f1e8;
        --linho-claro: #faf8f2;
        --verde: #85a68a;
        --verde-escuro: #55654c;
        --azul: #222b3a;
        --amarelo: #ceb431;
        --cinza: #7b8494;
        --verde-profundo: #2d5217;
    }

    .stApp {
        background-color: #f5f1e8;
        color: #222b3a;
    }

    [data-testid="stHeader"] { background: rgba(245, 241, 232, 0.92); }

    .block-container {
        max-width: 1200px;
        padding-top: 1.6rem;
        padding-bottom: 2.5rem;
    }

    .hero {
        width: 100%;
        box-sizing: border-box;
        background: linear-gradient(120deg, #85a68a, #55654c);
        padding: 32px 36px;
        border-radius: 22px;
        margin-bottom: 18px;
        color: #ffffff;
        box-shadow: 0 5px 18px rgba(34, 43, 58, 0.10);
    }

    .hero-label { font-size: 0.78rem; font-weight: 700; letter-spacing: 2px; margin-bottom: 10px; color: #e8ebf0; }
    .hero-title { font-size: 2.2rem; font-weight: 800; line-height: 1.2; margin-bottom: 10px; color: #ffffff; }
    .hero-description { font-size: 1rem; line-height: 1.55; color: #ffffff; max-width: 800px; }


    .suggestions-heading { color: #222b3a; font-size: 1.15rem; font-weight: 750; margin-bottom: 4px; }
    .suggestions-caption { color: #7b8494; font-size: 0.92rem; margin-bottom: 14px; }

    div.stButton > button {
        width: 100%; min-height: 62px; height: auto; white-space: normal;
        border-radius: 14px; border: 1px solid #85a68a;
        background-color: #f5f1e8; color: #222b3a;
        font-weight: 600; padding: 10px 14px; transition: 0.2s ease;
    }
    div.stButton > button:hover { background-color: #85a68a; color: #ffffff; border-color: #55654c; }

    /* Painel das perguntas frequentes: cor solicitada */
    [data-testid="stVerticalBlockBorderWrapper"]:has(.faq-panel-marker) {
        background: #afb5ac !important;
        border: 1px solid #afb5ac !important;
        border-radius: 18px !important;
        padding: 16px 18px !important;
    }
    [data-testid="stVerticalBlockBorderWrapper"]:has(.faq-panel-marker) [data-testid="stVerticalBlock"] {
        background: transparent !important;
    }
    .faq-panel-marker, .bot-message-marker, .user-message-marker {
        display: none !important;
    }

    [data-testid="stChatMessage"]:has(.bot-message-marker),
    [data-testid="stChatMessage"]:has(.user-message-marker) {
        display: flex !important;
        align-items: flex-start !important;
        gap: 3px !important;
        position: relative !important;
        box-sizing: border-box !important;
        border-radius: 18px !important;
        padding: 12px 14px !important;
        margin-top: 10px !important;
        margin-bottom: 14px !important;
        box-shadow: 0 3px 10px rgba(34, 43, 58, 0.10) !important;
        width: fit-content !important;
        max-width: 91% !important;
    }
    [data-testid="stChatMessage"]:has(.bot-message-marker) {
        flex-direction: row !important;
        background: #2d5217 !important;
        border: 1px solid #2d5217 !important;
        margin-left: 0 !important;
        margin-right: auto !important;
    }
    [data-testid="stChatMessage"]:has(.user-message-marker) {
        flex-direction: row-reverse !important;
        background: #55654c !important;
        border: 1px solid #55654c !important;
        margin-left: auto !important;
        margin-right: 0 !important;
    }
    [data-testid="stChatMessage"]:has(.bot-message-marker) [data-testid="stChatMessageAvatar"],
    [data-testid="stChatMessage"]:has(.user-message-marker) [data-testid="stChatMessageAvatar"] {
        position: relative !important;
        top: 16px !important;
        right: auto !important;
        bottom: auto !important;
        left: auto !important;
        transform: none !important;
        align-self: flex-start !important;
        flex: 0 0 24px !important;
        width: 24px !important;
        min-width: 24px !important;
        max-width: 24px !important;
        height: 24px !important;
        min-height: 24px !important;
        margin: 0 -10px 0 0 !important;
        padding: 2px !important;
        box-sizing: border-box !important;
    }
    [data-testid="stChatMessage"]:has(.bot-message-marker) [data-testid="stChatMessageAvatar"] {
        order: 0 !important;
    }
    [data-testid="stChatMessage"]:has(.user-message-marker) [data-testid="stChatMessageAvatar"] {
        order: 2 !important;
        margin: 0 0 0 -10px !important;
    }
    [data-testid="stChatMessage"]:has(.bot-message-marker) [data-testid="stChatMessageContent"],
    [data-testid="stChatMessage"]:has(.user-message-marker) [data-testid="stChatMessageContent"] {
        order: 1 !important;
        flex: 0 1 auto !important;
        width: fit-content !important;
        max-width: 100% !important;
        min-width: 0 !important;
        margin: 0 !important;
        padding: 0 !important;
        align-self: flex-start !important;
    }
    [data-testid="stChatMessage"]:has(.bot-message-marker) [data-testid="stMarkdownContainer"],
    [data-testid="stChatMessage"]:has(.user-message-marker) [data-testid="stMarkdownContainer"] {
        background: transparent !important;
        color: #ffffff !important;
        padding: 0 !important;
        margin: 0 !important;
    }
    [data-testid="stChatMessage"]:has(.bot-message-marker) [data-testid="stMarkdownContainer"] p,
    [data-testid="stChatMessage"]:has(.user-message-marker) [data-testid="stMarkdownContainer"] p {
        color: #ffffff !important;
        margin-top: 0 !important;
        margin-bottom: 0 !important;
        padding: 0 !important;
        line-height: 1.45 !important;
    }
    [data-testid="stChatMessage"]:has(.bot-message-marker) li,
    [data-testid="stChatMessage"]:has(.user-message-marker) li,
    [data-testid="stChatMessage"]:has(.bot-message-marker) span,
    [data-testid="stChatMessage"]:has(.user-message-marker) span {
        color: #ffffff !important;
    }

    /* Os dois participantes usam a mesma imagem de avatar */
    [data-testid="stChatMessageAvatar"] {
        background: linear-gradient(135deg, #85a68a 50%, #ceb431 50%) !important;
        border-radius: 50% !important;
        padding: 5px !important;
        overflow: hidden !important;
        box-sizing: border-box !important;
    }
    [data-testid="stChatMessageAvatar"] img {
        width: 100% !important;
        height: 100% !important;
        object-fit: contain !important;
        object-position: center center !important;
        display: block !important;
        margin: auto !important;
        background: transparent !important;
        border-radius: 50% !important;
    }

    /* Área atrás do campo acompanha a página; o campo em si é branco e simples */
    [data-testid="stBottom"],
    [data-testid="stBottom"] > div,
    .stChatFloatingInputContainer {
        background: #f5f1e8 !important;
        box-shadow: none !important;
    }
    [data-testid="stChatInput"] {
        background: #ffffff !important;
        border: 1px solid #85a68a !important;
        border-radius: 24px !important;
        box-shadow: none !important;
        outline: none !important;
        padding: 4px !important;
    }
    [data-testid="stChatInput"] > div,
    [data-testid="stChatInput"] div[data-baseweb="textarea"],
    [data-testid="stChatInput"] div[data-baseweb="base-input"],
    [data-testid="stChatInput"] textarea {
        background: #ffffff !important;
        border: 0 !important;
        outline: 0 !important;
        box-shadow: none !important;
        color: #222b3a !important;
    }
    [data-testid="stChatInput"]:focus-within {
        border: 1px solid #85a68a !important;
        box-shadow: none !important;
    }
    [data-testid="stChatInputSubmitButton"] {
        background-color: #55654c !important;
        color: #ffffff !important;
        border: 1px solid #55654c !important;
        border-radius: 50% !important;
    }
    [data-testid="stChatInputSubmitButton"]:hover {
        background-color: #2d5217 !important;
        border-color: #2d5217 !important;
    }

    [data-testid="stAlert"] { border-radius: 14px; }
    a { color: #2d5217 !important; font-weight: 600; }
    @media (max-width: 640px) {
        .hero { padding: 24px; }
        .hero-title { font-size: 1.7rem; }
        .hero-description { font-size: 0.9rem; }
    }
    </style>
    """,
    unsafe_allow_html=True
)


# -----------------------------------------------------------------------------------------------------
st.markdown(
    """
    <div class="hero">
        <div class="hero-label">ASSISTENTE VIRTUAL</div>
        <div class="hero-title">MEI e Receita Federal</div>
        <div class="hero-description">
            Tire suas dúvidas sobre MEI, SIMEI, Simples Nacional,
            Imposto de Renda e obrigações fiscais. Faça uma pergunta
            ou escolha uma das sugestões abaixo.
        </div>
    </div>
    """,
    unsafe_allow_html=True
)


# -----------------------------------------------------------------------------------------------------
def carregar_documentos():
    """Lê arquivos PDF e XLSX na pasta documents e em subpastas."""

    if not PASTA_DOCUMENTOS.exists():
        raise FileNotFoundError(
            "A pasta 'documents' não existe. Crie-a ao lado do app.py."
        )

    arquivos = sorted(
        arquivo for arquivo in PASTA_DOCUMENTOS.rglob("*")
        if arquivo.is_file()
        and arquivo.suffix.lower() in {".pdf", ".xlsx"}
    )

    if not arquivos:
        raise FileNotFoundError(
            "Nenhum arquivo PDF ou XLSX foi encontrado em 'documents'."
        )

    documentos = []

    for arquivo in arquivos:
        if arquivo.suffix.lower() == ".pdf":
            paginas = PyPDFLoader(str(arquivo)).load()
            for pagina in paginas:
                pagina.metadata["source"] = arquivo.name
                pagina.metadata["source_path"] = str(
                    arquivo.relative_to(BASE_DIR)
                )
            documentos.extend(paginas)

        elif arquivo.suffix.lower() == ".xlsx":
            workbook = load_workbook(
                filename=arquivo,
                read_only=True,
                data_only=True
            )

            for nome_aba in workbook.sheetnames:
                aba = workbook[nome_aba]
                linhas = []

                for linha in aba.iter_rows(values_only=True):
                    valores = [
                        str(valor).strip()
                        for valor in linha
                        if valor is not None and str(valor).strip()
                    ]
                    if valores:
                        linhas.append(" | ".join(valores))

                if linhas:
                    documentos.append(
                        Document(
                            page_content="\n".join(linhas),
                            metadata={
                                "source": arquivo.name,
                                "source_path": str(
                                    arquivo.relative_to(BASE_DIR)
                                ),
                                "sheet": nome_aba
                            }
                        )
                    )

            workbook.close()

    documentos.append(
        Document(
            page_content=(
                "O Microempreendedor Individual (MEI) é uma forma "
                "simplificada de formalização de quem trabalha por conta "
                "própria e exerce uma ocupação permitida para essa categoria. "
                "Ao se formalizar, o empreendedor obtém CNPJ e passa a ter "
                "direitos e obrigações próprios do enquadramento. O MEI é "
                "enquadrado no SIMEI, sistema de recolhimento em valores "
                "fixos mensais dos tributos abrangidos pelo Simples Nacional. "
                "Para permanecer como MEI, é necessário atender aos requisitos "
                "legais vigentes, incluindo limite de receita bruta, ocupações "
                "permitidas, regras de participação em outras empresas e "
                "limite de empregados. Limites e requisitos podem mudar por "
                "legislação; consulte sempre a legislação e os canais oficiais. "
                f"Fonte oficial: {LINK_MEI_PDF}"
            ),
            metadata={
                "source": "Complemento de definição MEI - Simples Nacional",
                "source_url": LINK_MEI_PDF
            }
        )
    )

    return documentos


# -----------------------------------------------------------------------------------------------------
@st.cache_resource(show_spinner=False)
def iniciar_rag(arquivos_info):
    """Carrega documentos e monta a base vetorial em memória."""
    documentos = carregar_documentos()

    separador = RecursiveCharacterTextSplitter(
        chunk_size=1000,
        chunk_overlap=200
    )
    partes = separador.split_documents(documentos)

    if not partes:
        raise ValueError(
            "Os documentos foram encontrados, mas nenhum texto foi extraído."
        )

    embeddings = HuggingFaceEmbeddings(
        model_name=(
            "sentence-transformers/"
            "paraphrase-multilingual-MiniLM-L12-v2"
        )
    )

    banco = Chroma.from_documents(
        documents=partes,
        embedding=embeddings
    )

    retriever = banco.as_retriever(
        search_type="similarity",
        search_kwargs={"k": 8}
    )

    llm = ChatGroq(
        model="openai/gpt-oss-120b",
        temperature=0,
        groq_api_key=GROQ_API_KEY
    )

    return retriever, llm


# -----------------------------------------------------------------------------------------------------
try:
    if not PASTA_DOCUMENTOS.exists():
        st.error("A pasta 'documents' não foi encontrada.")
        st.stop()

    arquivos_info = tuple(
        sorted(
            (
                str(arquivo.relative_to(BASE_DIR)),
                arquivo.stat().st_mtime,
                arquivo.stat().st_size
            )
            for arquivo in PASTA_DOCUMENTOS.rglob("*")
            if arquivo.is_file()
            and arquivo.suffix.lower() in {".pdf", ".xlsx"}
        )
    )

    if not arquivos_info:
        st.error(
            "A pasta 'documents' está vazia. Adicione pelo menos um PDF ou XLSX."
        )
        st.stop()

    with st.status(
        "Preparando os documentos e o assistente...",
        expanded=True
    ) as status:
        st.write("Verificando os documentos cadastrados...")
        st.write("Carregando o modelo de embeddings...")
        st.write("Organizando os trechos dos documentos para consulta...")
        st.write("Preparando o modelo de linguagem...")

        retriever, llm = iniciar_rag(arquivos_info)

        status.update(
            label="Assistente pronto!",
            state="complete",
            expanded=False
        )

except Exception as erro:
    st.error("Não foi possível preparar o chatbot.")
    st.exception(erro)
    st.stop()


# -----------------------------------------------------------------------------------------------------
if "mensagens" not in st.session_state:
    st.session_state.mensagens = [
        {"role": "assistant", "content": "Como posso ajudar?"}
    ]

if "pergunta_pendente" not in st.session_state:
    st.session_state.pergunta_pendente = None


def selecionar_pergunta(pergunta):
    st.session_state.pergunta_pendente = pergunta


# -----------------------------------------------------------------------------------------------------
perguntas_sugeridas = [
    "O que é um MEI?",
    "Quem pode ser MEI?",
    "Como faço para abrir um MEI?",
    "O que é o DAS e como ele é pago?",
    "O que é a declaração anual do MEI (DASN-SIMEI)?",
    "Todo MEI precisa declarar Imposto de Renda como pessoa física?",
    "O MEI é obrigado a emitir nota fiscal?",
    "O que acontece se o MEI ultrapassar o limite de faturamento?",
    "Como consultar ou regularizar débitos do MEI?"
]

with st.container(border=True):
    st.markdown('<span class="faq-panel-marker"></span>', unsafe_allow_html=True)
    st.markdown(
        '<div class="suggestions-heading">Perguntas frequentes</div>',
        unsafe_allow_html=True
    )
    st.markdown(
        '<div class="suggestions-caption">'
        'Selecione uma pergunta para começar ou digite sua própria dúvida abaixo.'
        '</div>',
        unsafe_allow_html=True
    )

    colunas = st.columns(3, gap="medium")

    for indice, pergunta_sugerida in enumerate(perguntas_sugeridas):
        with colunas[indice % 3]:
            st.button(
                pergunta_sugerida,
                key=f"sugestao_{indice}",
                on_click=selecionar_pergunta,
                args=(pergunta_sugerida,)
            )


# -----------------------------------------------------------------------------------------------------
st.markdown("### Conversa")

for mensagem in st.session_state.mensagens:
    avatar = str(AVATAR_ESTRELA) if AVATAR_ESTRELA.exists() else None
    with st.chat_message(mensagem["role"], avatar=avatar):
        marcador = "bot-message-marker" if mensagem["role"] == "assistant" else "user-message-marker"
        st.markdown(f'<span class="{marcador}"></span>', unsafe_allow_html=True)
        st.markdown(mensagem["content"])


# -----------------------------------------------------------------------------------------------------
pergunta_digitada = st.chat_input("Digite sua dúvida aqui...")

if pergunta_digitada:
    pergunta = pergunta_digitada
else:
    pergunta = st.session_state.pergunta_pendente
    st.session_state.pergunta_pendente = None


if pergunta:
    st.session_state.mensagens.append(
        {"role": "user", "content": pergunta}
    )

    avatar_conversa = str(AVATAR_ESTRELA) if AVATAR_ESTRELA.exists() else None
    with st.chat_message("user", avatar=avatar_conversa):
        st.markdown('<span class="user-message-marker"></span>', unsafe_allow_html=True)
        st.markdown(pergunta)

    with st.chat_message("assistant", avatar=avatar_conversa):
        st.markdown('<span class="bot-message-marker"></span>', unsafe_allow_html=True)
        with st.spinner("Consultando os documentos..."):
            try:
                documentos_encontrados = retriever.invoke(pergunta)

                contexto = "\n\n".join(
                    documento.page_content
                    for documento in documentos_encontrados
                    if documento.page_content.strip()
                )

                if not contexto.strip():
                    resposta = (
                        "Não encontrei informações suficientes nos documentos "
                        "disponíveis para responder com segurança. Consulte o "
                        f"[portal oficial da Receita Federal]({LINK_RECEITA})."
                    )
                    fontes = []

                else:
                    prompt = f"""
Você é um assistente virtual informativo especializado em MEI,
SIMEI, Simples Nacional, Imposto de Renda e Receita Federal.

Responda em português brasileiro, com clareza e linguagem acessível.

REGRAS:
1. Use o contexto fornecido como base da resposta.
2. Não invente valores, limites, datas, prazos ou obrigações.
3. Diferencie informações gerais de regras que dependem do ano-calendário.
4. Se a pergunta for conceitual e o contexto trouxer uma definição,
   responda diretamente antes de apresentar detalhes.
5. Se o contexto não for suficiente, diga isso claramente e indique
   a consulta à fonte oficial.
6. Não use o marcador [NAO_ENCONTRADO] como resposta visível.
7. Não trate materiais antigos como se fossem necessariamente a regra atual.

CONTEXTO:
{contexto}

PERGUNTA:
{pergunta}

RESPOSTA:
"""
                    resposta = llm.invoke(prompt).content.strip()

                    if "[NAO_ENCONTRADO]" in resposta:
                        resposta = (
                            "Não encontrei informações suficientes nos "
                            "documentos disponíveis para responder com segurança. "
                            f"Consulte o [portal oficial da Receita Federal]({LINK_RECEITA})."
                        )

                    fontes = sorted({
                        documento.metadata.get(
                            "source",
                            "Documento não identificado"
                        )
                        for documento in documentos_encontrados
                    })

                    if fontes:
                        resposta += (
                            "\n\n---\n"
                            "**Materiais recuperados para esta consulta:**"
                        )
                        for fonte in fontes:
                            resposta += f"\n- {fonte}"

                st.markdown(resposta)
                st.session_state.mensagens.append(
                    {"role": "assistant", "content": resposta}
                )

            except Exception as erro:
                mensagem_erro = (
                    "Ocorreu um erro ao consultar os documentos ou o modelo. "
                    "Tente novamente. Se persistir, verifique o terminal do VS Code.\n\n"
                    f"Detalhe técnico: `{erro}`"
                )
                st.error(mensagem_erro)
                st.session_state.mensagens.append(
                    {"role": "assistant", "content": mensagem_erro}
                )


# -----------------------------------------------------------------------------------------------------
st.markdown("---")
st.markdown(
    """
    <div style="
        text-align: center;
        color: #7b8494;
        font-size: 0.85rem;
        padding: 10px;
    ">
        Assistente virtual informativo. As respostas dependem dos documentos
        consultados e não substituem a legislação nem a orientação oficial.
    </div>
    """,
    unsafe_allow_html=True
)
