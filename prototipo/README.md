# ConsultaNF — Protótipo em C# (.NET 8 WPF)

Protótipo completo reescrito em **C# (.NET 8 + WPF)** mantendo a mesma interface, paleta de cores e todas as funcionalidades da versão Python original, com inicialização rápida, interface fluida e manipulação otimizada de planilhas Excel.

## Estrutura do Projeto

- `ConsultaNF.csproj` — Projeto .NET 8 WPF com dependências `ClosedXML` e `UglyToad.PdfPig`.
- `App.xaml` / `App.xaml.cs` — Tema claro, paleta (`#008a4f` / `#f4f7f6`), estilos arredondados e fluxo inicial de Login -> Sistema Principal.
- `Models/` — `AppConfig`, `NotaFiscalRegistro`, `XmlNotaData`, `PdfExtractResult`, `ChartBarItem`.
- `Services/`:
  - `ApiService.cs` — Integração assíncrona com ConsultaDanfe (gratuita) e MeuDanfe (paga em 3 etapas: `add`, `get/xml`, `get/da` + fallback).
  - `ExcelDatabaseService.cs` — Leitura/escrita otimizada em `.xlsx` com `ClosedXML` (com autoajuste em operação única e suporte a leitura mesmo com arquivo aberto).
  - `PdfService.cs` — Extração de DANFE via `PdfPig` + Regex.
  - `XmlParserService.cs` — Leitura de NF-e XML via `System.Xml.Linq`.
  - `ConfigService.cs` e `AppPaths.cs` — Persistência em `config_sistema.json` no mesmo formato da versão Python.
- `Controls/BarChartControl.xaml(.cs)` — Gráfico de barras nativo em WPF com exportação direta para PNG no relatório Excel.
- `Views/` — `LoginWindow`, `ManageUsersWindow`, `MainWindow` (3 abas), `ManualEntryWindow`, `EditNoteWindow`, `SettingsWindow`, `ReportWindow`, `InputDialogWindow`.

## Como Executar ou Compilar

### Executar direto (com .NET 8 SDK instalado):
```powershell
cd prototipo
dotnet run
```

### Gerar executável (`.exe`):
Execute `compilar.bat` ou rode:
```powershell
dotnet publish ConsultaNF.csproj -c Release -r win-x64 --self-contained false -o publish
```
*(Para gerar um executável que não exige o .NET 8 instalado no PC de destino, troque `--self-contained false` por `--self-contained true`.)*
