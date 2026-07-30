# Sistema de Recebimento de Materiais (ConsultaNF)

![Badge](https://img.shields.io/badge/Status-WIP-blue)
![Python](https://img.shields.io/badge/Python-3.x-blue)
![CustomTkinter](https://img.shields.io/badge/GUI-CustomTkinter-blueviolet)

Um sistema desktop moderno e eficiente desenvolvido em Python para o gerenciamento e recebimento de Notas Fiscais (NFe). O aplicativo permite a automação da entrada de dados, consulta de notas diretamente da SEFAZ (via API) e geração de relatórios gerenciais, com persistência de dados localmente em planilhas Excel.

## ✨ Funcionalidades Principais

*   **Bipagem Rápida (API):** Leitura de chave de acesso de 44 dígitos com preenchimento automático dos dados da nota fiscal (Fornecedor, Valor, Data de Emissão, Número da NF, etc).
*   **Importação de XML e PDF:** Extração inteligente e em segundo plano de dados a partir de arquivos XML e documentos em PDF, permitindo o lançamento de notas sem conexão à API ou arquivos locais.
*   **Gestão de Registros:** Interface completa para consulta, edição, exclusão e sinalização de notas fiscais com divergências ou problemas (NF Problema).
*   **Relatórios e Gráficos Inteligentes:** Geração de painéis gerenciais e exportação de resumos detalhados (com gráficos gerados via Matplotlib) diretamente para o Excel, agrupados por período, fornecedor ou colaborador.
*   **Integração Excel Nativa:** Todos os dados são consolidados em tempo real em uma planilha `.xlsx` organizada por abas (meses), com autoajuste de colunas.
*   **Multi-usuário Local:** Controle de acesso simples e gestão de lista de colaboradores (cadastro, seleção e exclusão).

## 💻 Tecnologias Utilizadas

*   **Linguagem:** [Python 3](https://www.python.org/)
*   **Interface Gráfica (GUI):** [CustomTkinter](https://github.com/TomSchimansky/CustomTkinter)
*   **Manipulação de Excel:** [OpenPyXL](https://openpyxl.readthedocs.io/en/stable/)
*   **Extração de PDF:** [PyPDF2](https://pypdf2.readthedocs.io/en/3.0.0/)
*   **Geração de Gráficos:** [Matplotlib](https://matplotlib.org/)
*   **Comunicação API:** `requests`

## 🚀 Como Executar o Projeto

### Pré-requisitos

Certifique-se de ter o Python instalado na sua máquina. Recomenda-se criar um ambiente virtual (venv).

### Instalação

1. Clone o repositório ou baixe o código fonte:
```bash
git clone https://github.com/SEU_USUARIO/ConsultaNF.git
cd ConsultaNF
```

2. Instale as dependências necessárias:
```bash
pip install customtkinter requests openpyxl PyPDF2 matplotlib tkcalendar Pillow
```

3. Execute a aplicação:
```bash
python main.py
```

## 🏗️ Arquitetura do Projeto

O sistema foi refatorado para uma arquitetura modular, separando as responsabilidades:
* `main.py`: Ponto de entrada da aplicação.
* `src/core/`: Módulos de regras de negócio (`api.py` para comunicação web, `database.py` para Excel).
* `src/ui/`: Módulos de interface gráfica (`login.py`, `main_app.py`).
* `src/utils/`: Ferramentas auxiliares (`pdf_handler.py`, `helpers.py`).
* `src/constants.py`: Definições globais de cores e caminhos.

## 🛠️ Como Utilizar

1. **Login:** Ao iniciar o sistema, selecione ou cadastre o seu nome de colaborador.
2. **Configuração Inicial:** O sistema solicitará a escolha de uma planilha existente ou a criação do arquivo Excel base onde os dados serão salvos (padrão: `Recebimento_Diario.xlsx`).
3. **Cadastro de Notas:** 
    *   Utilize um leitor de código de barras para ler a DANFE na aba "Cadastro" (no campo de 44 dígitos).
    *   Ou utilize os botões "Lançar via XML" e "Lançar via PDF" para importar o arquivo local.
    *   Informe a espécie do material, quantidade de volumes e conclua o registro.
4. **Consultas e Relatórios:** Navegue pelas abas superiores para pesquisar notas processadas, corrigir registros errados ou extrair relatórios de produtividade.

## 📦 Compilação (.exe)

Para compilar o código fonte em um executável autônomo (Windows), certifique-se de ter o `pyinstaller` instalado e execute o script `compilar.bat` presente na raiz do projeto (se disponível) ou execute o comando abaixo:

```bash
pyinstaller --noconfirm --onedir --windowed --icon "logo.ico" --add-data "logo.ico;." --add-data "logo.png;." "main.py"
```

## 📄 Licença / Autoria

Desenvolvido para automação de processos internos (Almoxarifado Litoral).
© Nathan Santos. Todos os direitos reservados.
