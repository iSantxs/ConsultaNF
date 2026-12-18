# Sistema de Recebimento de Materiais (ConsultaNF — C#)

![Status](https://img.shields.io/badge/Status-Ativo-brightgreen)
![.NET](https://img.shields.io/badge/.NET-8.0-512BD4)
![WPF](https://img.shields.io/badge/GUI-WPF-blue)

Aplicativo desktop em **C# (.NET 8 + WPF)** desenvolvido para gerenciamento e recebimento de Notas Fiscais Eletrônicas (NF-e). Automatiza a entrada de dados via leitor de código de barras (API SEFAZ / MeuDanfe), importação local de XML e PDF, consulta detalhada e geração de relatórios com gráficos em Excel.

## ✨ Funcionalidades Principais

* **Bipagem Rápida (API) com Validação Módulo 11:** Leitura de chave de acesso de 44 dígitos com validação matemática do dígito verificador antes da consulta online, pré-visualização dos dados da nota, botão de cancelar bipagem e limite de taxa/tentativas anti-bloqueio.
* **Importação Local de XML e PDF:** Leitura de arquivos XML (`System.Xml.Linq`) e extração em segundo plano de dados de DANFEs em PDF (`PdfPig`), com conversão automática para PDF quando disponível.
* **Conferência Completa:** Registro de Espécie, Volumes, múltiplas Ordens de Compra, Entrega no Prazo, Entrega Total, Temperatura (incluindo valor para opções `Sim` e `Não`), Item Não Padrão (`Setor` e `Classe`) e sinalização de `NF Problema`.
* **Consulta Avançada e Assíncrona:** Pesquisa em segundo plano sem travar a interface (mesmo com a planilha aberta no Excel para leitura), botão **Recentes**, filtros rápidos (*Todas*, *Com Problema*, *Em Atraso*, *Não Padrão*), edição, exclusão e download sob demanda de PDFs faltantes.
* **Relatórios e Gráficos Nativos:** Geração assíncrona de resumos gerenciais e gráficos de barras em WPF (`BarChartControl`), com exportação completa (resumo, gráfico PNG e todas as 18 colunas) para `.xlsx`.
* **Controle de Acesso:** Tela de login com seletor de colaboradores cadastrados e gerenciamento de usuários em `config_sistema.json`.

## 💻 Tecnologias Utilizadas

* **Linguagem / Plataforma:** [C# / .NET 8 (Windows)](https://dotnet.microsoft.com/)
* **Interface Gráfica:** [WPF (Windows Presentation Foundation)](https://learn.microsoft.com/dotnet/desktop/wpf/)
* **Manipulação de Excel:** [ClosedXML](https://github.com/ClosedXML/ClosedXML)
* **Extração de PDF:** [UglyToad.PdfPig](https://github.com/UglyToad/PdfPig)
* **Rede & XML:** `HttpClient` (`System.Net.Http`) e `System.Xml.Linq`

## 🏗️ Estrutura do Projeto

* `ConsultaNF.csproj` — Configuração do projeto `.NET 8.0` WPF e dependências NuGet.
* `App.xaml` / `App.xaml.cs` — Tema claro, paleta (`#008a4f` / `#f2f6f4`), estilos customizados e inicialização Login → Principal.
* `Models/` — `AppConfig`, `NotaFiscalRegistro`, `XmlNotaData`, `PdfExtractResult`, `ChartBarItem`.
* `Services/` — `ApiService`, `ExcelDatabaseService`, `PdfService`, `XmlParserService`, `ConfigService`, `AppPaths`.
* `Controls/` — `BarChartControl.xaml(.cs)` (gráfico de barras vetorial com exportação PNG).
* `Views/` — `LoginWindow`, `ManageUsersWindow`, `MainWindow`, `ManualEntryWindow`, `EditNoteWindow`, `SettingsWindow`, `ReportWindow`, `InputDialogWindow`.

## 🚀 Como Executar e Compilar

### Pré-requisitos
* [.NET 8.0 SDK (Windows x64)](https://dotnet.microsoft.com/download/dotnet/8.0)

### Executar em modo desenvolvimento
```powershell
dotnet run
```

### Compilar para `.exe` (Windows)
Execute o script `compilar.bat` ou rode:
```powershell
dotnet publish ConsultaNF.csproj -c Release -r win-x64 --self-contained false -o publish
```
*(Para gerar um executável que rode em PCs sem o .NET 8 Runtime instalado, altere `--self-contained false` para `--self-contained true`.)*

## 📄 Autoria

Desenvolvido para automação de processos internos (**Almoxarifado Litoral**).  
© Nathan Santos. Todos os direitos reservados.
