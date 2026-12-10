# Assistente Virtual — MEI e Receita Federal

## Sobre o projeto

O Assistente Virtual MEI e Receita Federal é uma aplicação desenvolvida em Python com Streamlit, utilizando inteligência artificial e a técnica de Retrieval-Augmented Generation (RAG) para responder dúvidas relacionadas ao Microempreendedor Individual (MEI), SIMEI, Simples Nacional, Imposto de Renda e assuntos relacionados à Receita Federal.

O objetivo é facilitar a consulta de informações presentes nos documentos cadastrados no sistema, oferecendo respostas em linguagem acessível e indicando os materiais utilizados na consulta.

## Funcionalidades

- Consulta de informações a partir de documentos cadastrados.
- Leitura de arquivos PDF e XLSX.
- Divisão dos documentos em trechos para facilitar a recuperação de informações.
- Geração de embeddings para pesquisa semântica.
- Recuperação dos trechos mais relevantes para cada pergunta.
- Geração de respostas utilizando o modelo de linguagem disponibilizado pela Groq.
- Exibição dos materiais recuperados durante a consulta.
- Perguntas frequentes para facilitar a utilização.
- Indicação de fontes oficiais quando os documentos disponíveis não forem suficientes.

## Tecnologias utilizadas

- Python
- Streamlit
- LangChain
- Chroma
- Hugging Face Sentence Transformers
- Groq API
- PyPDF
- OpenPyXL

## Arquitetura e funcionamento

O sistema utiliza a arquitetura RAG (Retrieval-Augmented Generation), que combina recuperação de informações com geração de respostas por inteligência artificial.

O funcionamento ocorre nas seguintes etapas:

1. **Carregamento dos documentos:** os arquivos PDF e XLSX armazenados na pasta `documents` são identificados e processados.
2. **Divisão em trechos:** os documentos são fragmentados em partes menores para facilitar a pesquisa.
3. **Geração de embeddings:** os trechos são convertidos em representações vetoriais utilizando um modelo multilíngue do Hugging Face.
4. **Armazenamento vetorial:** os vetores são organizados no Chroma para permitir a recuperação por similaridade.
5. **Recuperação de informações:** quando o usuário envia uma pergunta, o sistema busca os trechos mais relevantes.
6. **Geração da resposta:** o contexto recuperado é enviado ao modelo de linguagem disponibilizado pela Groq.
7. **Exibição:** a resposta é apresentada ao usuário, acompanhada dos materiais recuperados quando disponíveis.

## Organização do projeto

```text
chatbot/
├── app.py
├── requirements.txt
├── README.md
├── .gitignore
├── .env
├── assets/
│   ├── estrela.png
│   └── icon.png
├── documents/
│   ├── MEI/
│   ├── SIMPLES_NACIONAL/
│   ├── RETENCOES/
│   └── IRPF/
└── .streamlit/
    └── config.toml
```

A pasta `assets` contém as imagens utilizadas na interface. A pasta `documents` reúne os materiais utilizados como base de consulta pelo chatbot.

O arquivo `.env` armazena a chave de acesso à API durante a execução local e não deve ser publicado no repositório.

## Requisitos

- Python instalado.
- Chave de API da Groq.
- Dependências listadas em `requirements.txt`.
- Documentos de consulta organizados na pasta `documents`.

## Instalação e execução local

1. Clone ou baixe o repositório.
2. Abra a pasta do projeto no terminal.
3. Crie um ambiente virtual:

```bash
python -m venv venv
```

4. Ative o ambiente virtual no Windows:

```powershell
.\venv\Scripts\Activate.ps1
```

5. Instale as dependências:

```bash
python -m pip install -r requirements.txt
```

6. Crie um arquivo `.env` na pasta principal e configure sua chave:

```env
GROQ_API_KEY=sua_chave_da_groq
```

7. Execute a aplicação:

```bash
python -m streamlit run app.py
```

A aplicação será disponibilizada localmente pelo Streamlit.

## Publicação

O projeto pode ser publicado utilizando GitHub e Streamlit Community Cloud.

### GitHub

O GitHub é utilizado para armazenar o código-fonte e controlar as versões do projeto.

O repositório deve conter o código, os arquivos de dependências, as imagens necessárias e os documentos utilizados pelo chatbot.

O arquivo `.env`, ambientes virtuais e informações secretas não devem ser enviados ao repositório.

### Streamlit Community Cloud

O Streamlit Community Cloud permite hospedar a aplicação e disponibilizá-la por meio de um endereço público.

Para a publicação, é necessário conectar o repositório do GitHub, selecionar a branch principal e indicar o arquivo `app.py`.

A chave `GROQ_API_KEY` deve ser configurada na área de Secrets da aplicação.

## Segurança

A chave de acesso à API deve ser mantida em variáveis de ambiente ou no sistema de Secrets da plataforma de hospedagem.

Não publique chaves de API, senhas ou outros dados confidenciais no GitHub.

## Observações

As respostas geradas dependem dos documentos cadastrados e dos trechos recuperados pelo sistema. O chatbot possui finalidade informativa e não substitui a consulta à legislação vigente, aos canais oficiais da Receita Federal ou a profissionais habilitados.

Os documentos utilizados devem ser revisados periodicamente para evitar a utilização de informações desatualizadas.

## Autoria

Projeto acadêmico desenvolvido como parte das atividades de estágio supervisionado do curso de Ciência da Computação.