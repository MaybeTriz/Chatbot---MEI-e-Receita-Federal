
import os
import re
import unicodedata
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

LINK_MEI = (
    "https://www.gov.br/empresas-e-negocios/pt-br/"
    "empreendedor/servicos-para-mei"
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

    [data-testid="stHeader"] {
        background: rgba(245, 241, 232, 0.92);
    }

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

    .hero-label {
        font-size: 0.78rem;
        font-weight: 700;
        letter-spacing: 2px;
        margin-bottom: 10px;
        color: #e8ebf0;
    }

    .hero-title {
        font-size: 2.2rem;
        font-weight: 800;
        line-height: 1.2;
        margin-bottom: 10px;
        color: #ffffff;
    }

    .hero-description {
        font-size: 1rem;
        line-height: 1.55;
        color: #ffffff;
        max-width: 800px;
    }

    .suggestions-heading {
        color: #222b3a;
        font-size: 1.15rem;
        font-weight: 750;
        margin-bottom: 4px;
    }

    .suggestions-caption {
        color: #7b8494;
        font-size: 0.92rem;
        margin-bottom: 14px;
    }

    div.stButton > button {
        width: 100%;
        min-height: 62px;
        height: auto;
        white-space: normal;
        border-radius: 14px;
        border: 1px solid #85a68a;
        background-color: #f5f1e8;
        color: #222b3a;
        font-weight: 600;
        padding: 10px 14px;
        transition: 0.2s ease;
    }

    div.stButton > button:hover {
        background-color: #85a68a;
        color: #ffffff;
        border-color: #55654c;
    }

    [data-testid="stVerticalBlockBorderWrapper"]:has(.faq-panel-marker) {
        background: #afb5ac !important;
        border: 1px solid #afb5ac !important;
        border-radius: 18px !important;
        padding: 16px 18px !important;
    }

    [data-testid="stVerticalBlockBorderWrapper"]:has(.faq-panel-marker)
    [data-testid="stVerticalBlock"] {
        background: transparent !important;
    }

    .faq-panel-marker,
    .bot-message-marker,
    .user-message-marker {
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

    [data-testid="stChatMessage"]:has(.bot-message-marker)
    [data-testid="stChatMessageAvatar"],
    [data-testid="stChatMessage"]:has(.user-message-marker)
    [data-testid="stChatMessageAvatar"] {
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

    [data-testid="stChatMessage"]:has(.bot-message-marker)
    [data-testid="stChatMessageAvatar"] {
        order: 0 !important;
    }

    [data-testid="stChatMessage"]:has(.user-message-marker)
    [data-testid="stChatMessageAvatar"] {
        order: 2 !important;
        margin: 0 0 0 -10px !important;
    }

    [data-testid="stChatMessage"]:has(.bot-message-marker)
    [data-testid="stChatMessageContent"],
    [data-testid="stChatMessage"]:has(.user-message-marker)
    [data-testid="stChatMessageContent"] {
        order: 1 !important;
        flex: 0 1 auto !important;
        width: fit-content !important;
        max-width: 100% !important;
        min-width: 0 !important;
        margin: 0 !important;
        padding: 0 !important;
        align-self: flex-start !important;
    }

    [data-testid="stChatMessage"]:has(.bot-message-marker)
    [data-testid="stMarkdownContainer"],
    [data-testid="stChatMessage"]:has(.user-message-marker)
    [data-testid="stMarkdownContainer"] {
        background: transparent !important;
        color: #ffffff !important;
        padding: 0 !important;
        margin: 0 !important;
    }

    [data-testid="stChatMessage"]:has(.bot-message-marker)
    [data-testid="stMarkdownContainer"] p,
    [data-testid="stChatMessage"]:has(.user-message-marker)
    [data-testid="stMarkdownContainer"] p {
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

    [data-testid="stAlert"] {
        border-radius: 14px;
    }

    a,
    a:visited {
        color: #89F336 !important;
        font-weight: 700 !important;
        text-decoration: underline !important;
    }

    a:hover,
    a:active,
    a:focus {
        color: #CCFF00 !important;
    }

    [data-testid="stChatMessage"] a,
    [data-testid="stChatMessage"] a:visited {
        color: #89F336 !important;
    }

    [data-testid="stChatMessage"] a:hover,
    [data-testid="stChatMessage"] a:active,
    [data-testid="stChatMessage"] a:focus {
        color: #CCFF00 !important;
    }

    @media (max-width: 640px) {
        .hero {
            padding: 24px;
        }

        .hero-title {
            font-size: 1.7rem;
        }

        .hero-description {
            font-size: 0.9rem;
        }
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
    if not PASTA_DOCUMENTOS.exists():
        raise FileNotFoundError(
            "A pasta 'documents' não existe. Crie-a ao lado do app.py."
        )

    arquivos = sorted(
        arquivo
        for arquivo in PASTA_DOCUMENTOS.rglob("*")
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

    documentos = [
        documento
        for documento in documentos
        if documento.page_content.strip()
    ]

    if not documentos:
        raise ValueError(
            "Os arquivos foram encontrados, mas nenhum texto foi extraído."
        )

    return documentos


# -----------------------------------------------------------------------------------------------------
@st.cache_resource(show_spinner=False)
def iniciar_rag(arquivos_info):
    documentos = carregar_documentos()

    separador = RecursiveCharacterTextSplitter(
        chunk_size=1000,
        chunk_overlap=200
    )

    partes = separador.split_documents(documentos)

    if not partes:
        raise ValueError(
            "Nenhum trecho de texto foi gerado a partir dos documentos."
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

    llm = ChatGroq(
        model="openai/gpt-oss-120b",
        temperature=0,
        groq_api_key=GROQ_API_KEY
    )

    return banco, llm


# -----------------------------------------------------------------------------------------------------
def normalizar_pergunta(pergunta):
    """
    Normaliza a pergunta para melhorar a recuperação dos documentos.
    Não altera o texto original exibido ao usuário.
    """

    texto = pergunta.lower().strip()

    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(
        caractere
        for caractere in texto
        if not unicodedata.combining(caractere)
    )

    substituicoes = {
        r"\boq\b": "o que",
        r"\bo q\b": "o que",
        r"\bvc\b": "voce",
        r"\bvcs\b": "voces",
        r"\bpq\b": "porque",
        r"\bpfv\b": "por favor",
        r"\bpf\b": "por favor",
        r"\bpra\b": "para",
        r"\bpro\b": "para o",
        r"\bta\b": "esta",
        r"\btbm\b": "tambem",
        r"\bq\b": "que",
        r"\bnd\b": "nada",
        r"\bnao sei se\b": "gostaria de saber se"
    }

    for padrao, substituicao in substituicoes.items():
        texto = re.sub(padrao, substituicao, texto)

    texto = re.sub(r"[^\w\s]", " ", texto)
    texto = re.sub(r"\s+", " ", texto)

    return texto.strip()


# -----------------------------------------------------------------------------------------------------
def criar_variacoes_busca(pergunta):
    """
    Cria buscas alternativas a partir da intenção da pergunta.
    As variações ajudam a encontrar documentos com termos diferentes.
    """

    original = pergunta.strip()
    normalizada = normalizar_pergunta(pergunta)

    consultas = [
        original,
        normalizada
    ]

    texto = normalizada

    grupos_intencao = [
        (
            [
                "vantagem", "beneficio", "vale a pena",
                "direito", "facilidade"
            ],
            [
                "quais sao os beneficios e vantagens de ser microempreendedor individual MEI",
                "beneficios direitos facilidades vantagens do MEI",
                "vantagens da formalizacao como microempreendedor individual"
            ]
        ),
        (
            [
                "o que e", "quem e", "significa",
                "definicao", "conceito", "entender"
            ],
            [
                "definicao conceito significado de Microempreendedor Individual MEI",
                "quem e considerado microempreendedor individual",
                "caracteristicas e funcionamento do MEI"
            ]
        ),
        (
            [
                "quem pode", "requisito", "pode ser",
                "impedimento", "condicao"
            ],
            [
                "requisitos condicoes impedimentos para ser MEI",
                "quem pode se formalizar como microempreendedor individual",
                "criterios para enquadramento como MEI"
            ]
        ),
        (
            [
                "abrir", "formalizar", "formalizacao",
                "inscricao", "registrar", "cadastro"
            ],
            [
                "como se formalizar abrir registrar MEI passo a passo",
                "procedimento de inscricao do microempreendedor individual",
                "cadastro e formalizacao do MEI"
            ]
        ),
        (
            [
                "dasn", "declaracao anual",
                "declaracao do mei", "declarar faturamento"
            ],
            [
                "DASN SIMEI declaracao anual simplificada do MEI",
                "prazo obrigatoriedade preenchimento entrega declaracao anual MEI",
                "informacoes declaradas pelo microempreendedor individual"
            ]
        ),
        (
            [
                "boleto", "pagamento mensal",
                "guia mensal", "contribuicao mensal"
            ],
            [
                "DAS documento de arrecadacao do Simples Nacional MEI",
                "pagamento mensal guia DAS vencimento valor",
                "recolhimento de tributos do microempreendedor individual"
            ]
        ),
        (
            [
                "faturamento", "limite", "ultrapassar",
                "exceder", "receita bruta"
            ],
            [
                "limite anual de faturamento receita bruta do MEI",
                "excesso de faturamento desenquadramento do MEI",
                "consequencias de ultrapassar o limite de receita do MEI"
            ]
        ),
        (
            [
                "nota fiscal", "emitir nota",
                "notas fiscais", "nf", "nfs"
            ],
            [
                "obrigatoriedade de emissao de nota fiscal pelo MEI",
                "emissao de nota fiscal de servicos e produtos pelo MEI",
                "situacoes em que o microempreendedor individual deve emitir nota"
            ]
        ),
        (
            [
                "imposto de renda", "irpf", "pessoa fisica",
                "declaracao de renda", "declarar imposto"
            ],
            [
                "MEI e declaracao do Imposto de Renda da Pessoa Fisica IRPF",
                "obrigatoriedade de declarar imposto de renda como pessoa fisica",
                "rendimentos do MEI e tributacao da pessoa fisica"
            ]
        ),
        (
            [
                "debito", "divida", "atraso",
                "regularizar", "regularizacao", "pendencia"
            ],
            [
                "debitos pendencias e dividas do MEI",
                "como regularizar pendencias fiscais do microempreendedor individual",
                "consulta e pagamento de debitos do MEI"
            ]
        )
    ]

    for palavras, variacoes in grupos_intencao:
        encontrou = any(
            re.search(
                rf"\b{re.escape(palavra)}\b",
                texto
            )
            for palavra in palavras
        )

        if encontrou:
            consultas.extend(variacoes)

    # Identifica a guia DAS sem confundir a palavra "das"
    # utilizada normalmente em frases da língua portuguesa.
    menciona_das = (
        bool(re.search(r"\bdas\b", texto))
        and (
            bool(re.search(r"\bmei\b", texto))
            or any(
                palavra in texto
                for palavra in [
                    "guia",
                    "boleto",
                    "pagamento",
                    "vencimento",
                    "contribuicao"
                ]
            )
        )
    )

    if menciona_das:
        consultas.extend([
            "DAS documento de arrecadacao do Simples Nacional MEI",
            "pagamento mensal guia DAS vencimento valor",
            "recolhimento de tributos do microempreendedor individual"
        ])

    # Remove consultas repetidas após normalização.
    consultas_unicas = []
    consultas_normalizadas = set()

    for consulta in consultas:
        chave = normalizar_pergunta(consulta)

        if chave and chave not in consultas_normalizadas:
            consultas_unicas.append(consulta)
            consultas_normalizadas.add(chave)

    # Limita a quantidade de buscas para evitar excesso de processamento.
    return consultas_unicas[:6]


# -----------------------------------------------------------------------------------------------------
def buscar_documentos(banco, pergunta, quantidade=12):
    """
    Realiza buscas com a pergunta original e suas variações.
    Junta os resultados e remove documentos repetidos.
    """

    consultas = criar_variacoes_busca(pergunta)

    documentos_unicos = []
    identificadores = set()

    for consulta in consultas:
        resultados = banco.similarity_search(
            consulta,
            k=5
        )

        for documento in resultados:
            conteudo = documento.page_content.strip()

            if not conteudo:
                continue

            metadata = documento.metadata

            identificador = (
                metadata.get("source_path", metadata.get("source", "")),
                metadata.get("page", ""),
                metadata.get("sheet", ""),
                conteudo[:300]
            )

            if identificador not in identificadores:
                identificadores.add(identificador)
                documentos_unicos.append(documento)

            if len(documentos_unicos) >= quantidade:
                return documentos_unicos

    return documentos_unicos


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
            "A pasta 'documents' está vazia. "
            "Adicione pelo menos um PDF ou XLSX."
        )
        st.stop()

    # Inicialização sem exibir as etapas técnicas na tela.
    banco, llm = iniciar_rag(arquivos_info)

except Exception:
    st.error(
        "Não foi possível preparar o chatbot. "
        "Verifique os documentos e as configurações do aplicativo."
    )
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
def criar_resposta_nao_encontrada():
    return (
        "Não encontrei informações suficientes sobre essa pergunta "
        "nos documentos disponíveis na minha base. Para evitar "
        "fornecer uma informação incorreta, recomendo consultar "
        f"[os serviços oficiais para MEI]({LINK_MEI})."
    )


def montar_contexto(documentos):
    partes_contexto = []

    for indice, documento in enumerate(documentos, start=1):
        fonte = documento.metadata.get(
            "source",
            "Documento não identificado"
        )

        pagina = documento.metadata.get("page")

        identificacao = f"Documento: {fonte}"

        if pagina is not None:
            identificacao += f" | Página: {int(pagina) + 1}"

        aba = documento.metadata.get("sheet")

        if aba:
            identificacao += f" | Planilha: {aba}"

        partes_contexto.append(
            f"[TRECHO {indice}]\n"
            f"{identificacao}\n"
            f"{documento.page_content}"
        )

    return "\n\n".join(partes_contexto)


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
    st.markdown(
        '<span class="faq-panel-marker"></span>',
        unsafe_allow_html=True
    )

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
        marcador = (
            "bot-message-marker"
            if mensagem["role"] == "assistant"
            else "user-message-marker"
        )

        st.markdown(
            f'<span class="{marcador}"></span>',
            unsafe_allow_html=True
        )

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

    avatar_conversa = (
        str(AVATAR_ESTRELA)
        if AVATAR_ESTRELA.exists()
        else None
    )

    with st.chat_message("user", avatar=avatar_conversa):
        st.markdown(
            '<span class="user-message-marker"></span>',
            unsafe_allow_html=True
        )
        st.markdown(pergunta)

    with st.chat_message("assistant", avatar=avatar_conversa):
        st.markdown(
            '<span class="bot-message-marker"></span>',
            unsafe_allow_html=True
        )

        with st.spinner("Só um instante..."):
            try:
                # Busca ampliada: pergunta original + variações.
                documentos_encontrados = buscar_documentos(
                    banco,
                    pergunta,
                    quantidade=12
                )

                documentos_encontrados = [
                    documento
                    for documento in documentos_encontrados
                    if documento.page_content.strip()
                ]

                if not documentos_encontrados:
                    resposta = criar_resposta_nao_encontrada()

                else:
                    contexto = montar_contexto(documentos_encontrados)

                    prompt = f"""
Você é um assistente virtual especializado em MEI, SIMEI,
Simples Nacional, retenções tributárias, Imposto de Renda
e serviços relacionados à Receita Federal.

Sua tarefa é responder às perguntas utilizando os documentos
recuperados da base de conhecimento.

O usuário pode escrever de maneira informal, usar abreviações,
não utilizar acentos, cometer erros simples de digitação ou
formular uma pergunta de diferentes maneiras.

Interprete corretamente a intenção da pergunta, considerando
sinônimos, expressões equivalentes, paráfrases e linguagem informal.

Por exemplo:
- "oq é mei?" significa "O que é MEI?"
- "como faço pra abrir um mei?" significa "Como abrir um MEI?"
- "mei tem q pagar todo mês?" significa "O MEI precisa realizar
  pagamentos mensais?"
- "qual a vantagem de ser mei?" significa "Quais são os benefícios
  e vantagens de ser microempreendedor individual?"

Essas equivalências servem somente para compreender a pergunta.
A resposta deve continuar sendo fundamentada exclusivamente
nas informações presentes nos documentos fornecidos.

REGRAS OBRIGATÓRIAS:

1. Utilize exclusivamente as informações presentes no CONTEXTO
DOCUMENTAL abaixo.

2. Não utilize seu conhecimento geral para completar informações
que não aparecem no contexto.

3. Não invente leis, alíquotas, valores, prazos, procedimentos,
requisitos ou obrigações.

4. Analise todos os trechos disponibilizados antes de decidir
se existe informação suficiente para responder.

5. Os documentos podem conter informações em diferentes trechos.
Considere a combinação deles quando forem complementares.

6. Não exija que a pergunta tenha exatamente as mesmas palavras
utilizadas no documento. Reconheça perguntas equivalentes,
sinônimos e diferentes formas de perguntar sobre o mesmo assunto.

7. Se os documentos não apresentarem informações suficientes,
estiverem incompletos ou não responderem ao que foi perguntado,
retorne exatamente:
[NAO_ENCONTRADO]

8. Se a pergunta não estiver relacionada aos assuntos cobertos
pela base documental, retorne exatamente:
[NAO_ENCONTRADO]

9. Nunca invente que consultou um documento ou que determinada
informação consta nele.

10. Se os documentos apresentarem informações antigas ou não
indicarem o período de validade, avise que é necessário confirmar
a informação em fonte oficial atualizada.

11. Não confunda assuntos apenas porque utilizam palavras
parecidas. A resposta precisa tratar da mesma dúvida apresentada
pelo usuário.

FORMATO DA RESPOSTA:

- Responda em português brasileiro.
- Seja claro, objetivo e didático.
- Explique os termos técnicos quando necessário.
- Organize a resposta em tópicos quando isso facilitar a compreensão.
- Não mencione informações que não estejam sustentadas pelos documentos.
- Não inclua referências que não estejam presentes no contexto.

CONTEXTO DOCUMENTAL:

{contexto}

PERGUNTA DO USUÁRIO:

{pergunta}

RESPOSTA:

Se houver informação documental suficiente, responda com base nela.

Se não houver informação suficiente, retorne somente:
[NAO_ENCONTRADO]
"""

                    resultado_llm = llm.invoke(prompt)

                    resposta = resultado_llm.content.strip()

                    if "[NAO_ENCONTRADO]" in resposta:
                        resposta = criar_resposta_nao_encontrada()

                    else:
                        fontes = {}

                        for documento in documentos_encontrados:
                            nome = documento.metadata.get(
                                "source",
                                "Documento não identificado"
                            )

                            pagina = documento.metadata.get("page")

                            if nome not in fontes:
                                fontes[nome] = set()

                            if pagina is not None:
                                fontes[nome].add(int(pagina) + 1)

                        if fontes:
                            resposta += (
                                "\n\n---\n"
                                "**Documentos consultados:**"
                            )

                            for nome, paginas in sorted(fontes.items()):
                                if paginas:
                                    paginas_texto = ", ".join(
                                        str(p) for p in sorted(paginas)
                                    )

                                    resposta += (
                                        f"\n- {nome} "
                                        f"(página(s) {paginas_texto})"
                                    )
                                else:
                                    resposta += f"\n- {nome}"

                st.markdown(resposta)

                st.session_state.mensagens.append(
                    {"role": "assistant", "content": resposta}
                )

            except Exception:
                mensagem_erro = (
                    "Ocorreu um erro ao consultar os documentos ou o modelo. "
                    "Tente novamente. Se o problema persistir, verifique "
                    "os registros do aplicativo."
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
