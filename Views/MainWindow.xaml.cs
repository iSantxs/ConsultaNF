using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using ConsultaNF.Models;
using ConsultaNF.Services;
using Microsoft.Win32;

namespace ConsultaNF.Views;

public partial class MainWindow : Window
{
    private readonly string _nomeColaborador;
    private readonly ConfigService _configService = new();
    private readonly ExcelDatabaseService _db = new();
    private readonly ApiService _api = new();
    private readonly SemaphoreSlim _apiThrottleLock = new(1, 1);

    private AppConfig _config = new();
    private HashSet<string> _chavesRegistradas = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, int> _chavesFalhas = new();
    private DateTime _lastApiCallUtc = DateTime.MinValue;
    private bool _isProcessing;

    // Estado da NF atual
    private string? _chaveAtual;
    private string? _nfAtual;
    private string? _fornecedorAtual;
    private string _dataEmissaoAtual = string.Empty;
    private string _valorAtual = string.Empty;
    private string? _pdfB64Atual;
    private string _textoProblema = string.Empty;
    private readonly List<string> _listaOcsAtual = new();

    // Paginação e filtros da consulta
    private List<NotaFiscalRegistro> _resultadosBrutosBusca = new();
    private List<NotaFiscalRegistro> _resultadosBusca = new();
    private bool _consultaJaExecutada;
    private int _indiceResultado;
    private const int ResultadosPorPagina = 15;
    private Button? _btnCarregarMais;

    // Dados do último relatório
    private List<NotaFiscalRegistro> _dadosBrutosRelatorio = new();
    private string _resumoTextoExcel = string.Empty;
    private ReportWindow? _reportWindow;
    private int _importSessionId;

    public bool InicializadoComSucesso { get; private set; }

    public MainWindow(string nomeColaborador)
    {
        InitializeComponent();
        _nomeColaborador = nomeColaborador;
        AppPaths.AplicarIcone(this);

        TxtColaboradorLogado.Text = $"Colaborador Logado:\n{_nomeColaborador}";
        DpPesquisaData.SelectedDate = DateTime.Today;
        DpRelIni.SelectedDate = DateTime.Today;
        DpRelFim.SelectedDate = DateTime.Today;

        _config = _configService.Carregar();

        if (!VerificarBancoDados())
        {
            InicializadoComSucesso = false;
            return;
        }

        CarregarConfigEChaves();
        if (!PrepararAmbiente())
        {
            InicializadoComSucesso = false;
            return;
        }

        PreencherCombosIniciais();
        _ = CarregarLogoAsync();

        AdicionarLog("Sistema pronto. Aguardando bipe da nota...");
        Loaded += (_, _) => TxtChave.Focus();
        InicializadoComSucesso = true;
    }

    private bool VerificarBancoDados()
    {
        if (!string.IsNullOrWhiteSpace(_config.ExcelPath) && File.Exists(_config.ExcelPath))
        {
            return true;
        }

        var resposta = MessageBox.Show(
            "Nenhum banco de dados encontrado ou o arquivo foi movido.\n\n" +
            "SIM: Selecionar uma planilha existente.\n" +
            "NÃO: Criar uma planilha nova agora.\n" +
            "CANCELAR: Fechar o sistema.",
            "Configuração Inicial",
            MessageBoxButton.YesNoCancel,
            MessageBoxImage.Question);

        if (resposta == MessageBoxResult.Cancel)
        {
            return false;
        }

        if (resposta == MessageBoxResult.Yes)
        {
            var dlg = new OpenFileDialog
            {
                Title = "Selecione a Planilha",
                Filter = "Excel files (*.xlsx)|*.xlsx"
            };
            if (dlg.ShowDialog() != true) return false;
            _config.ExcelPath = dlg.FileName;
        }
        else
        {
            var dlg = new SaveFileDialog
            {
                Title = "Onde deseja salvar a nova planilha?",
                DefaultExt = ".xlsx",
                FileName = "Recebimento_Diario.xlsx",
                Filter = "Excel files (*.xlsx)|*.xlsx"
            };
            if (dlg.ShowDialog() != true) return false;
            _config.ExcelPath = dlg.FileName;
        }

        _configService.Salvar(_config);
        return true;
    }

    private void CarregarConfigEChaves()
    {
        _config = _configService.Carregar();
        _chavesRegistradas = _db.CarregarChavesRegistradas(_config.ExcelPath);
    }

    private bool PrepararAmbiente()
    {
        if (!Directory.Exists(_config.PastaPdfs))
        {
            try { Directory.CreateDirectory(_config.PastaPdfs); } catch { }
        }

        string abaAtual = AppPaths.ObterAbaMesAtual();

        try
        {
            _db.InicializarPlanilha(_config.ExcelPath, abaAtual);
            return true;
        }
        catch (IOException)
        {
            MessageBox.Show(this,
                $"Feche a planilha '{_config.ExcelPath}' antes de abrir o sistema!",
                "Erro Fatal",
                MessageBoxButton.OK,
                MessageBoxImage.Error);
            return false;
        }
        catch (Exception ex)
        {
            MessageBox.Show(this,
                $"Falha ao iniciar banco de dados: {ex.Message}",
                "Erro Crítico",
                MessageBoxButton.OK,
                MessageBoxImage.Error);
            return true;
        }
    }

    private void PreencherCombosIniciais()
    {
        CmbEspecie.ItemsSource = null;
        CmbEspecie.ItemsSource = _config.Especies;
        CmbEspecie.SelectedIndex = -1;

        CmbPesquisaColab.ItemsSource = null;
        CmbPesquisaColab.ItemsSource = _config.Usuarios;
        if (_config.Usuarios.Count > 0) CmbPesquisaColab.SelectedIndex = 0;

        var relColabs = new List<string> { "Todos" };
        relColabs.AddRange(_config.Usuarios);
        CmbRelColab.ItemsSource = relColabs;
        CmbRelColab.SelectedIndex = 0;
    }

    private async Task CarregarLogoAsync()
    {
        try
        {
            string localLogo = AppPaths.GetResourcePath("logo.png");
            byte[]? imgBytes = null;

            if (File.Exists(localLogo))
            {
                imgBytes = await File.ReadAllBytesAsync(localLogo);
            }
            else
            {
                imgBytes = await _api.BaixarBytesAsync("https://www.unimedvr.com.br/litoral/img/logo-nova.png");
            }

            if (imgBytes != null && imgBytes.Length > 0)
            {
                var bitmap = new BitmapImage();
                using var ms = new MemoryStream(imgBytes);
                bitmap.BeginInit();
                bitmap.CacheOption = BitmapCacheOption.OnLoad;
                bitmap.StreamSource = ms;
                bitmap.EndInit();
                bitmap.Freeze();

                ImgLogo.Source = bitmap;
                ImgLogo.Visibility = Visibility.Visible;
                TxtOfflineLogo.Visibility = Visibility.Collapsed;
                return;
            }
        }
        catch
        {
            // Fallback offline abaixo
        }

        ImgLogo.Visibility = Visibility.Collapsed;
        TxtOfflineLogo.Visibility = Visibility.Visible;
    }

    private bool VerificarDuplicidade(string chave) =>
        _chavesRegistradas.Contains(chave.Trim());

    private void AdicionarLog(string mensagem)
    {
        string linha = $"{DateTime.Now:HH:mm:ss} - {mensagem}\n";
        TxtLog.AppendText(linha);
        TxtLog.ScrollToEnd();
    }

    // =========================================================================
    // VALIDAÇÕES DE INPUT
    // =========================================================================
    private void OnlyDigits_PreviewTextInput(object sender, TextCompositionEventArgs e) =>
        e.Handled = !e.Text.All(char.IsDigit);

    private void OnlyDigits_Pasting(object sender, DataObjectPastingEventArgs e)
    {
        if (e.DataObject.GetDataPresent(typeof(string)))
        {
            string text = (string)e.DataObject.GetData(typeof(string))!;
            if (!text.All(char.IsDigit)) e.CancelCommand();
        }
        else e.CancelCommand();
    }

    private void TempDecimal_PreviewTextInput(object sender, TextCompositionEventArgs e)
    {
        var tb = (TextBox)sender;
        string proposed = tb.Text.Remove(tb.SelectionStart, tb.SelectionLength).Insert(tb.SelectionStart, e.Text);
        e.Handled = !Regex.IsMatch(proposed, @"^-?\d*[.,]?\d*$");
    }

    private void TempDecimal_Pasting(object sender, DataObjectPastingEventArgs e)
    {
        if (e.DataObject.GetDataPresent(typeof(string)))
        {
            string text = (string)e.DataObject.GetData(typeof(string))!;
            if (!Regex.IsMatch(text, @"^-?\d*[.,]?\d*$")) e.CancelCommand();
        }
        else e.CancelCommand();
    }

    // =========================================================================
    // SIDEBAR BUTTONS
    // =========================================================================
    private void BtnAbrirPlanilha_Click(object sender, RoutedEventArgs e)
    {
        if (File.Exists(_config.ExcelPath))
        {
            try
            {
                Process.Start(new ProcessStartInfo(_config.ExcelPath) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, $"Não foi possível abrir o arquivo.\nDetalhe: {ex.Message}", "Erro", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        else
        {
            MessageBox.Show(this, "O arquivo Excel ainda não foi criado ou não foi encontrado.", "Aviso", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    private void BtnAjustes_Click(object sender, RoutedEventArgs e)
    {
        var settings = new SettingsWindow(
            _config,
            _configService,
            onExcelChanged: () =>
            {
                _chavesRegistradas = _db.CarregarChavesRegistradas(_config.ExcelPath);
            },
            onEspeciesChanged: () =>
            {
                CmbEspecie.ItemsSource = null;
                CmbEspecie.ItemsSource = _config.Especies;
            })
        {
            Owner = this
        };
        settings.ShowDialog();
    }

    private void BtnReload_Click(object sender, RoutedEventArgs e)
    {
        CarregarConfigEChaves();
        PrepararAmbiente();
        PreencherCombosIniciais();
        LimparConsulta();
        MessageBox.Show(this, "Sistema recarregado com as últimas atualizações da planilha!", "Atualização", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    // =========================================================================
    // ABA 1: CADASTRO E API
    // =========================================================================
    private async void TxtChave_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            e.Handled = true;
            await IniciarConsultaApiAsync();
        }
    }

    private void TxtOc_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            AdicionarOcAuto();
            e.Handled = true;
        }
    }

    private void BtnAddOc_Click(object sender, RoutedEventArgs e) => AdicionarOcAuto();

    private void AdicionarOcAuto()
    {
        string nova = TxtOc.Text.Trim();
        if (!string.IsNullOrEmpty(nova))
        {
            _listaOcsAtual.Add(nova);
            TxtOc.Text = string.Empty;
            LblOcsAuto.Text = $"OCs: {string.Join(", ", _listaOcsAtual)}";
        }
    }

    private void BtnClearOc_Click(object sender, RoutedEventArgs e)
    {
        _listaOcsAtual.Clear();
        LblOcsAuto.Text = "OCs: Nenhuma";
    }

    private void CmbTemp_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (TxtTempValor == null) return;
        string sel = (CmbTemp.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? string.Empty;
        if (sel is "Sim" or "Não")
        {
            TxtTempValor.Visibility = Visibility.Visible;
        }
        else
        {
            TxtTempValor.Visibility = Visibility.Collapsed;
            TxtTempValor.Text = string.Empty;
        }
    }

    private void ChkNaoPadrao_Changed(object sender, RoutedEventArgs e)
    {
        if (PanelNaoPadrao == null) return;
        if (ChkNaoPadrao.IsChecked == true)
        {
            PanelNaoPadrao.Visibility = Visibility.Visible;
        }
        else
        {
            PanelNaoPadrao.Visibility = Visibility.Collapsed;
            TxtSetor.Text = string.Empty;
            TxtClasse.Text = string.Empty;
        }
    }

    private void ChkProblema_Click(object sender, RoutedEventArgs e)
    {
        if (ChkProblema.IsChecked == true)
        {
            var dlg = new InputDialogWindow("Relatar Problema", "Qual é o problema desta nota?") { Owner = this };
            if (dlg.ShowDialog() == true && !string.IsNullOrWhiteSpace(dlg.InputText))
            {
                _textoProblema = dlg.InputText.ToUpperInvariant();
            }
            else
            {
                ChkProblema.IsChecked = false;
                _textoProblema = string.Empty;
            }
        }
        else
        {
            _textoProblema = string.Empty;
        }
    }

    private async Task RespeitarRateLimitApiAsync()
    {
        await _apiThrottleLock.WaitAsync();
        try
        {
            var elapsed = (DateTime.UtcNow - _lastApiCallUtc).TotalMilliseconds;
            if (elapsed < 600)
            {
                await Task.Delay((int)(600 - elapsed));
            }
            _lastApiCallUtc = DateTime.UtcNow;
        }
        finally
        {
            _apiThrottleLock.Release();
        }
    }

    private void MostrarLoadingApi(string mensagem)
    {
        TxtLoadingApi.Text = mensagem;
        PanelLoadingApi.Visibility = Visibility.Visible;
    }

    private void OcultarLoadingApi()
    {
        PanelLoadingApi.Visibility = Visibility.Collapsed;
    }

    private async Task IniciarConsultaApiAsync()
    {
        if (_isProcessing) return;

        string chave = TxtChave.Text.Replace(" ", "").Trim();
        if (chave.Length != 44 || !chave.All(char.IsDigit))
        {
            MessageBox.Show(this, "A chave deve conter exatamente 44 números.", "Chave Inválida", MessageBoxButton.OK, MessageBoxImage.Warning);
            TxtChave.Text = string.Empty;
            return;
        }

        if (!AppPaths.ValidarChaveAcessoMod11(chave))
        {
            MessageBox.Show(this,
                "A chave informada é inválida (dígito verificador Módulo 11 incorreto).\nVerifique a leitura do código de barras e tente novamente.",
                "Chave Inválida",
                MessageBoxButton.OK,
                MessageBoxImage.Warning);
            TxtChave.Text = string.Empty;
            return;
        }

        if (VerificarDuplicidade(chave))
        {
            MessageBox.Show(this, "ATENÇÃO! Esta Nota Fiscal já foi recebida anteriormente.", "Nota Duplicada", MessageBoxButton.OK, MessageBoxImage.Error);
            TxtChave.Text = string.Empty;
            return;
        }

        if (_chavesFalhas.TryGetValue(chave, out int tentativas) && tentativas >= 3)
        {
            MessageBox.Show(this,
                "Esta chave falhou repetidas vezes na consulta.\nPara evitar bloqueios de IP na API, ela foi suspensa temporariamente.\nPor favor, insira os dados manualmente ou por XML/PDF.",
                "Bloqueio de Segurança",
                MessageBoxButton.OK,
                MessageBoxImage.Error);
            TxtChave.Text = string.Empty;
            return;
        }

        _isProcessing = true;
        TxtChave.IsEnabled = false;
        MostrarLoadingApi("Consultando dados da NF na SEFAZ...");
        AdicionarLog("Buscando dados da NF na Sefaz...");

        try
        {
            await RespeitarRateLimitApiAsync();
            var (xmlString, pdfB64) = await _api.ConsultarApiGratuitaAsync(chave);
            OcultarLoadingApi();
            ProcessarXmlRecebido(chave, xmlString, pdfB64);
        }
        catch (Exception ex)
        {
            OcultarLoadingApi();
            await PerguntarApiPagaAsync(chave, ex.Message);
        }
        finally
        {
            OcultarLoadingApi();
            _isProcessing = false;
        }
    }

    private async Task PerguntarApiPagaAsync(string chave, string motivo)
    {
        AdicionarLog($"Falha na API Gratuita: {motivo}");
        var resp = MessageBox.Show(this,
            $"{motivo}\n\nDeseja realizar a consulta paga utilizando a API MeuDanfe (Custo: R$ 0,03)?",
            "Consulta Gratuita Falhou",
            MessageBoxButton.YesNo,
            MessageBoxImage.Question);

        if (resp == MessageBoxResult.Yes)
        {
            _isProcessing = true;
            MostrarLoadingApi("Consultando nota na API MeuDanfe...");
            AdicionarLog("Iniciando consulta paga (MeuDanfe)...");
            try
            {
                string apiKey = _config.ApiKeyMeuDanfe?.Trim() ?? string.Empty;
                if (string.IsNullOrEmpty(apiKey))
                {
                    OcultarLoadingApi();
                    PerguntarPreenchimentoManual(chave, "Chave de API do MeuDanfe não configurada em Ajustes.");
                    return;
                }

                await RespeitarRateLimitApiAsync();
                var (xmlString, pdfB64) = await _api.ConsultarApiPagaAsync(chave, apiKey);
                OcultarLoadingApi();
                ProcessarXmlRecebido(chave, xmlString, pdfB64);
            }
            catch (Exception ex)
            {
                OcultarLoadingApi();
                PerguntarPreenchimentoManual(chave, ex.Message);
            }
            finally
            {
                OcultarLoadingApi();
                _isProcessing = false;
            }
        }
        else
        {
            PerguntarPreenchimentoManual(chave, motivo);
        }
    }

    private void ProcessarXmlRecebido(string chave, string xmlString, string? pdfB64)
    {
        try
        {
            var data = XmlParserService.ParseXmlString(xmlString);
            PrepararSalvamento(chave, data.NumeroNf, data.Fornecedor, data.QtdVolumes, data.ValorTotal, data.DataEmissao, pdfB64);
        }
        catch (Exception ex)
        {
            PerguntarPreenchimentoManual(chave, $"Falha ao ler XML: {ex.Message}");
        }
    }

    private void PerguntarPreenchimentoManual(string chave, string motivo)
    {
        _chavesFalhas[chave] = _chavesFalhas.GetValueOrDefault(chave, 0) + 1;
        AdicionarLog($"Falha na API: {motivo}");

        var resp = MessageBox.Show(this,
            $"{motivo}\n\nDeseja cadastrar os dados desta nota manualmente agora?",
            "Consulta Falhou",
            MessageBoxButton.YesNo,
            MessageBoxImage.Question);

        if (resp == MessageBoxResult.Yes)
        {
            AbrirPopupManual(chave: chave);
        }
        else
        {
            AdicionarLog("Cadastro manual cancelado pelo usuário.");
            TxtChave.IsEnabled = true;
            TxtChave.Text = string.Empty;
            TxtChave.Focus();
        }
    }

    private void PrepararSalvamento(string chave, string nf, string fornecedor, string qvol, string valor, string dataEmissao, string? pdfB64)
    {
        _chaveAtual = chave;
        _nfAtual = nf;
        _fornecedorAtual = fornecedor;
        _dataEmissaoAtual = dataEmissao;
        _pdfB64Atual = pdfB64;
        _valorAtual = valor;

        string valorDisplay = "-";
        if (NotaFiscalRegistro.TryParseDecimal(valor, out decimal decVal))
        {
            valorDisplay = $"R$ {decVal.ToString("N2", new CultureInfo("pt-BR"))}";
        }
        else if (!string.IsNullOrWhiteSpace(valor))
        {
            valorDisplay = $"R$ {valor}";
        }

        TxtPreviewFornecedor.Text = $"🏢 {(string.IsNullOrWhiteSpace(fornecedor) ? "Desconhecido" : fornecedor)}";
        TxtPreviewDetalhes.Text = $"📄 NF: {nf}   •   Emissão: {(string.IsNullOrWhiteSpace(dataEmissao) ? "-" : dataEmissao)}   •   💰 Valor: {valorDisplay}";
        CardPreviewNf.Visibility = Visibility.Visible;

        TxtVolumes.Text = qvol ?? string.Empty;
        if (!string.IsNullOrWhiteSpace(qvol))
        {
            AdicionarLog($"NF {nf} pronta! Volumes automáticos detectados.");
        }
        else
        {
            AdicionarLog($"NF {nf} pronta! Por favor, confirme a Espécie e Volumes.");
        }

        BtnRegistrar.IsEnabled = true;
    }

    private void BtnCancelarBipagem_Click(object sender, RoutedEventArgs e)
    {
        LimparFormularioCadastro();
        AdicionarLog("Bipagem/nota atual cancelada pelo usuário.");
    }

    private void BtnLancarXml_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog
        {
            Title = "Selecione o arquivo XML",
            Filter = "Arquivos XML (*.xml)|*.xml"
        };
        if (dlg.ShowDialog(this) != true) return;

        try
        {
            var data = XmlParserService.ParseXmlFile(dlg.FileName);

            if (!string.IsNullOrWhiteSpace(data.Chave) && VerificarDuplicidade(data.Chave))
            {
                MessageBox.Show(this,
                    "A chave extraída deste XML já consta na planilha de Recebimento!",
                    "Nota Duplicada",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
                return;
            }

            _pdfB64Atual = null;
            int sessionSnapshot = ++_importSessionId;
            _ = Task.Run(async () =>
            {
                string? b64 = await _api.ConverterXmlParaPdfAsync(dlg.FileName);
                if (!string.IsNullOrWhiteSpace(b64))
                {
                    Dispatcher.Invoke(() =>
                    {
                        if (_importSessionId == sessionSnapshot)
                        {
                            _pdfB64Atual = b64;
                        }
                    });
                }
            });

            AdicionarLog("XML lido com sucesso. Confirme os dados.");
            AbrirPopupManual(
                chave: data.Chave,
                nf: data.NumeroNf,
                fornecedor: data.Fornecedor,
                dataEmissao: data.DataEmissao,
                qvol: data.QtdVolumes,
                valor: data.ValorTotal);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Arquivo XML inválido ou corrompido.\n{ex.Message}", "Erro de Leitura", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private async void BtnLancarPdf_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog
        {
            Title = "Selecione o arquivo PDF",
            Filter = "Arquivos PDF (*.pdf)|*.pdf"
        };
        if (dlg.ShowDialog(this) != true) return;

        AdicionarLog("📄 PDF selecionado. Processando em segundo plano...");
        BtnRegistrar.IsEnabled = false;
        _isProcessing = true;
        MostrarLoadingApi("Extraindo informações do arquivo PDF...");

        try
        {
            var resultado = await Task.Run(() => PdfService.ProcessarPdf(dlg.FileName));
            OcultarLoadingApi();
            _pdfB64Atual = resultado.PdfBase64;
            AbrirPopupManual(
                chave: resultado.Chave,
                nf: resultado.NumeroNf,
                fornecedor: resultado.Fornecedor,
                dataEmissao: resultado.DataEmissao,
                valor: resultado.ValorTotal);
        }
        catch (Exception ex)
        {
            OcultarLoadingApi();
            MessageBox.Show(this, $"Falha ao processar o arquivo PDF: {ex.Message}", "Erro", MessageBoxButton.OK, MessageBoxImage.Error);
        }
        finally
        {
            OcultarLoadingApi();
            _isProcessing = false;
        }
    }

    private void AbrirPopupManual(
        string chave = "",
        string nf = "",
        string fornecedor = "",
        string dataEmissao = "",
        string qvol = "",
        string valor = "")
    {
        var popup = new ManualEntryWindow(
            _config.Especies,
            VerificarDuplicidade,
            chave, nf, fornecedor, dataEmissao, qvol, valor)
        {
            Owner = this
        };

        if (popup.ShowDialog() == true)
        {
            AdicionarLog("Dados confirmados.");
            _chaveAtual = popup.Chave;
            _nfAtual = popup.NumeroNf;
            _fornecedorAtual = popup.Fornecedor;
            _dataEmissaoAtual = popup.DataEmissao;
            _valorAtual = popup.ValorTotal;
            _textoProblema = popup.TextoProblema;

            CmbEspecie.SelectedItem = popup.Especie;
            TxtVolumes.Text = popup.QtdVolumes;

            _listaOcsAtual.Clear();
            TxtOc.Text = popup.OrdemCompra;
            LblOcsAuto.Text = "OCs: Nenhuma";

            SelecionarComboItem(CmbPrazo, popup.EntregaNoPrazo);
            SelecionarComboItem(CmbTemp, popup.TemperaturaTipo);
            if (popup.TemperaturaTipo is "Sim" or "Não")
            {
                TxtTempValor.Visibility = Visibility.Visible;
                TxtTempValor.Text = popup.TemperaturaValor;
            }
            else
            {
                TxtTempValor.Visibility = Visibility.Collapsed;
                TxtTempValor.Text = string.Empty;
            }

            SelecionarComboItem(CmbEntregaTotal, popup.EntregaTotal);

            if (popup.IsNaoPadrao)
            {
                ChkNaoPadrao.IsChecked = true;
                PanelNaoPadrao.Visibility = Visibility.Visible;
                TxtSetor.Text = popup.Setor;
                TxtClasse.Text = popup.Classe;
            }
            else
            {
                ChkNaoPadrao.IsChecked = false;
                PanelNaoPadrao.Visibility = Visibility.Collapsed;
                TxtSetor.Text = string.Empty;
                TxtClasse.Text = string.Empty;
            }

            ChkProblema.IsChecked = popup.TemProblema;
            SalvarRegistroExcel();
        }
        else
        {
            // Fechou no X -> reseta estado do formulário corretamente
            _importSessionId++;
            _chaveAtual = null;
            _nfAtual = null;
            _fornecedorAtual = null;
            _dataEmissaoAtual = string.Empty;
            _valorAtual = string.Empty;
            _pdfB64Atual = null;
            BtnRegistrar.IsEnabled = false;
            TxtChave.IsEnabled = true;
            TxtChave.Text = string.Empty;
            TxtChave.Focus();
        }
    }

    private void BtnRegistrar_Click(object sender, RoutedEventArgs e) => SalvarRegistroExcel();

    private void SalvarRegistroExcel()
    {
        if (string.IsNullOrEmpty(_chaveAtual)) return;

        string especie = CmbEspecie.SelectedItem?.ToString()?.Trim() ?? string.Empty;
        string volumes = TxtVolumes.Text.Trim();
        string oc = _listaOcsAtual.Count > 0 ? string.Join(", ", _listaOcsAtual) : TxtOc.Text.Trim();
        string prazo = (CmbPrazo.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Antecipado";

        string tempVal = (CmbTemp.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Não se aplica";
        string temp;
        if (tempVal is "Sim" or "Não")
        {
            string v = TxtTempValor.Text.Trim();
            temp = !string.IsNullOrEmpty(v) ? $"{tempVal} ({v})" : tempVal;
        }
        else
        {
            temp = tempVal;
        }

        string entregaTotal = (CmbEntregaTotal.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Sim";
        string setor = ChkNaoPadrao.IsChecked == true ? TxtSetor.Text.Trim().ToUpperInvariant() : string.Empty;
        string classe = ChkNaoPadrao.IsChecked == true ? AppPaths.ToTitleCasePtBr(TxtClasse.Text) : string.Empty;

        if (string.IsNullOrEmpty(especie) || especie == "Selecione..." || string.IsNullOrEmpty(volumes))
        {
            MessageBox.Show(this, "Preencha a Espécie e Volumes corretamente antes de salvar.", "Aviso", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        DateTime agora = DateTime.Now;
        string dataAtual = agora.ToString("dd/MM/yy");
        string horaAtual = agora.ToString("HH:mm");
        string abaAtual = AppPaths.ObterAbaMesAtual();

        string caminhoHiperlink = string.Empty;
        if (!string.IsNullOrWhiteSpace(_pdfB64Atual))
        {
            try
            {
                string b64Limpo = _pdfB64Atual;
                if (b64Limpo.Contains("base64,", StringComparison.OrdinalIgnoreCase))
                {
                    b64Limpo = b64Limpo.Split("base64,", StringSplitOptions.None)[1];
                }

                string chave10 = _chaveAtual.Length >= 10 ? _chaveAtual[..10] : _chaveAtual;
                string nomePdf = $"NF_{_nfAtual}_{chave10}.pdf";
                string mesNome = AppPaths.Meses[agora.Month - 1];
                string pastaMes = Path.Combine(_config.PastaPdfs, mesNome);
                if (!Directory.Exists(pastaMes))
                {
                    Directory.CreateDirectory(pastaMes);
                }

                string caminhoAbsoluto = Path.GetFullPath(Path.Combine(pastaMes, nomePdf));
                File.WriteAllBytes(caminhoAbsoluto, Convert.FromBase64String(b64Limpo));

                string basePastaName = new DirectoryInfo(_config.PastaPdfs).Name;
                string caminhoRelativo = $@".\{basePastaName}\{mesNome}\{nomePdf}";
                caminhoHiperlink = $"=HYPERLINK(\"{caminhoRelativo}\", \"Abrir PDF\")";
            }
            catch (Exception ex)
            {
                AdicionarLog($"Aviso: Não foi possível gerar o PDF: {ex.Message}");
            }
        }

        try
        {
            string statusProblema = (ChkProblema.IsChecked == true || !string.IsNullOrWhiteSpace(_textoProblema))
                ? _textoProblema
                : string.Empty;

            var novaNota = new NotaFiscalRegistro
            {
                DataRecebimento = dataAtual,
                Colaborador = _nomeColaborador,
                Fornecedor = _fornecedorAtual ?? string.Empty,
                NotaFiscal = _nfAtual ?? string.Empty,
                DataEmissao = _dataEmissaoAtual,
                ChaveAcesso = _chaveAtual,
                Especie = especie,
                QtdVolumes = volumes,
                ValorTotal = _valorAtual,
                HorarioRecebimento = horaAtual,
                NfProblema = statusProblema,
                LinkPdf = caminhoHiperlink,
                OrdemCompra = oc,
                EntregaNoPrazo = prazo,
                Temperatura = temp,
                EntregaTotal = entregaTotal,
                SetorDestino = setor,
                ClasseProduto = classe
            };

            bool salvo = false;
            while (!salvo)
            {
                try
                {
                    _db.SalvarNota(_config.ExcelPath, abaAtual, novaNota);
                    salvo = true;
                }
                catch (IOException)
                {
                    var resp = MessageBox.Show(this,
                        $"A planilha '{_config.ExcelPath}' está aberta em outro programa.\n\nFeche a planilha e clique em 'Repetir' (OK/Sim).\nSe clicar em 'Cancelar', esta nota NÃO será salva!",
                        "Erro de Permissão",
                        MessageBoxButton.OKCancel,
                        MessageBoxImage.Warning);

                    if (resp == MessageBoxResult.Cancel)
                    {
                        return;
                    }
                }
            }

            _chavesRegistradas.Add(_chaveAtual);
            AdicionarLog($"✅ Sucesso! NF {_nfAtual} armazenada na aba '{abaAtual}'.");
            MessageBox.Show(this, $"A Nota Fiscal {_nfAtual} foi registrada com sucesso!", "Sucesso", MessageBoxButton.OK, MessageBoxImage.Information);

            LimparFormularioCadastro();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Falha ao salvar no Excel: {ex.Message}", "Erro Crítico", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void LimparFormularioCadastro()
    {
        _importSessionId++;
        _chaveAtual = null;
        _nfAtual = null;
        _fornecedorAtual = null;
        _pdfB64Atual = null;
        _dataEmissaoAtual = string.Empty;
        _textoProblema = string.Empty;
        _valorAtual = string.Empty;

        TxtChave.IsEnabled = true;
        TxtChave.Text = string.Empty;
        TxtVolumes.Text = string.Empty;
        CmbEspecie.SelectedIndex = -1;
        TxtOc.Text = string.Empty;
        _listaOcsAtual.Clear();
        LblOcsAuto.Text = "OCs: Nenhuma";

        SelecionarComboItem(CmbPrazo, "Antecipado");
        SelecionarComboItem(CmbTemp, "Não se aplica");
        TxtTempValor.Text = string.Empty;
        TxtTempValor.Visibility = Visibility.Collapsed;
        SelecionarComboItem(CmbEntregaTotal, "Sim");

        ChkNaoPadrao.IsChecked = false;
        PanelNaoPadrao.Visibility = Visibility.Collapsed;
        TxtSetor.Text = string.Empty;
        TxtClasse.Text = string.Empty;

        ChkProblema.IsChecked = false;
        CardPreviewNf.Visibility = Visibility.Collapsed;
        BtnRegistrar.IsEnabled = false;
        TxtChave.Focus();
    }

    private static void SelecionarComboItem(ComboBox cmb, string valor)
    {
        foreach (ComboBoxItem item in cmb.Items)
        {
            if (string.Equals(item.Content?.ToString(), valor, StringComparison.OrdinalIgnoreCase))
            {
                cmb.SelectedItem = item;
                break;
            }
        }
    }

    // =========================================================================
    // ABA 2: CONSULTA DE ENTRADAS
    // =========================================================================
    private void CmbModoPesquisa_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (TxtPesquisa == null || DpPesquisaData == null || CmbPesquisaColab == null) return;

        string modo = (CmbModoPesquisa.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Chave de Acesso";
        TxtPesquisa.Visibility = Visibility.Collapsed;
        DpPesquisaData.Visibility = Visibility.Collapsed;
        CmbPesquisaColab.Visibility = Visibility.Collapsed;

        if (modo is "Data Recebimento" or "Data Emissão")
        {
            DpPesquisaData.Visibility = Visibility.Visible;
        }
        else if (modo == "Colaborador")
        {
            CmbPesquisaColab.Visibility = Visibility.Visible;
        }
        else
        {
            TxtPesquisa.Visibility = Visibility.Visible;
        }
    }

    private async void TxtPesquisa_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            await RealizarConsultaAsync();
        }
    }

    private async void BtnBuscar_Click(object sender, RoutedEventArgs e) => await RealizarConsultaAsync();
    private async void BtnRecentes_Click(object sender, RoutedEventArgs e) => await RealizarConsultaAsync(forcarListarTodas: true);

    private async void FiltroRapido_Click(object sender, RoutedEventArgs e)
    {
        if (!_consultaJaExecutada)
        {
            await RealizarConsultaAsync(forcarListarTodas: true);
        }
        else
        {
            AplicarFiltroRapidoEMostrar();
        }
    }

    private void BtnLimparConsulta_Click(object sender, RoutedEventArgs e) => LimparConsulta();

    private void BtnConfigDirPdfs_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFolderDialog
        {
            Title = "Mudar Diretório Base de PDFs"
        };

        if (dlg.ShowDialog(this) == true)
        {
            _config.PastaPdfs = dlg.FolderName;
            _configService.Salvar(_config);
            MessageBox.Show(this, $"Os novos PDFs serão salvos em:\n{_config.PastaPdfs}", "Sucesso", MessageBoxButton.OK, MessageBoxImage.Information);
        }
    }

    private void LimparConsulta()
    {
        TxtPesquisa.Text = string.Empty;
        _resultadosBrutosBusca.Clear();
        _resultadosBusca.Clear();
        _consultaJaExecutada = false;
        RbFiltroTodas.IsChecked = true;
        TxtContagemConsulta.Text = string.Empty;
        ResultadosStack.Children.Clear();
        ResultadosStack.Children.Add(new TextBlock
        {
            Text = "Escolha um modo de pesquisa, digite o termo e aperte Enter (ou clique em Recentes).",
            FontFamily = new FontFamily("Segoe UI"),
            FontSize = 14,
            Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#66756e")),
            HorizontalAlignment = HorizontalAlignment.Center,
            Margin = new Thickness(0, 28, 0, 0)
        });

        string modo = (CmbModoPesquisa.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? string.Empty;
        if (modo is not ("Data Recebimento" or "Data Emissão" or "Colaborador"))
        {
            TxtPesquisa.Focus();
        }
    }

    private async Task RealizarConsultaAsync(bool forcarListarTodas = false)
    {
        string modo = (CmbModoPesquisa.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Chave de Acesso";
        string termo;

        if (forcarListarTodas)
        {
            termo = string.Empty;
        }
        else if (modo is "Data Recebimento" or "Data Emissão")
        {
            termo = DpPesquisaData.SelectedDate?.ToString("dd/MM/yy") ?? string.Empty;
        }
        else if (modo == "Colaborador")
        {
            termo = CmbPesquisaColab.SelectedItem?.ToString()?.Trim().ToLowerInvariant() ?? string.Empty;
        }
        else if (modo == "Chave de Acesso")
        {
            termo = TxtPesquisa.Text.Replace(" ", "").Trim().ToLowerInvariant();
        }
        else
        {
            termo = TxtPesquisa.Text.Trim().ToLowerInvariant();
        }

        ResultadosStack.Children.Clear();
        _btnCarregarMais = null;
        TxtContagemConsulta.Text = "Buscando...";

        if (!File.Exists(_config.ExcelPath))
        {
            TxtContagemConsulta.Text = string.Empty;
            ResultadosStack.Children.Add(new TextBlock
            {
                Text = "A planilha ainda não foi criada.",
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 14,
                Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#d9534f")),
                HorizontalAlignment = HorizontalAlignment.Center,
                Margin = new Thickness(0, 24, 0, 0)
            });
            return;
        }

        ResultadosStack.Children.Add(new TextBlock
        {
            Text = "⏳ Pesquisando registros na planilha...",
            FontFamily = new FontFamily("Segoe UI"),
            FontSize = 13.5,
            Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#66756e")),
            HorizontalAlignment = HorizontalAlignment.Center,
            Margin = new Thickness(0, 28, 0, 0)
        });

        BtnBuscar.IsEnabled = false;
        BtnRecentes.IsEnabled = false;

        try
        {
            string excelPath = _config.ExcelPath;
            var encontrados = await Task.Run(() => _db.BuscarNotas(excelPath, modo, termo));
            _resultadosBrutosBusca = encontrados;
            _consultaJaExecutada = true;

            AplicarFiltroRapidoEMostrar(termo);
        }
        catch (Exception ex)
        {
            TxtContagemConsulta.Text = string.Empty;
            ResultadosStack.Children.Clear();
            ResultadosStack.Children.Add(new TextBlock
            {
                Text = $"Erro ao ler a planilha: {ex.Message}",
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 13,
                Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#d9534f")),
                HorizontalAlignment = HorizontalAlignment.Center,
                Margin = new Thickness(0, 24, 0, 0)
            });
        }
        finally
        {
            BtnBuscar.IsEnabled = true;
            BtnRecentes.IsEnabled = true;
        }
    }

    private void AplicarFiltroRapidoEMostrar(string? termoPesquisado = null)
    {
        IEnumerable<NotaFiscalRegistro> query = _resultadosBrutosBusca;

        if (RbFiltroProblema.IsChecked == true)
        {
            query = query.Where(r => r.TemProblema);
        }
        else if (RbFiltroAtraso.IsChecked == true)
        {
            query = query.Where(r => string.Equals(r.EntregaNoPrazo.Trim(), "Não", StringComparison.OrdinalIgnoreCase));
        }
        else if (RbFiltroNaoPadrao.IsChecked == true)
        {
            query = query.Where(r => r.TemNaoPadrao);
        }

        _resultadosBusca = query.ToList();
        _indiceResultado = 0;
        ResultadosStack.Children.Clear();
        _btnCarregarMais = null;

        TxtContagemConsulta.Text = $"{_resultadosBusca.Count} registro(s)";

        if (_resultadosBusca.Count == 0)
        {
            string msg = string.IsNullOrWhiteSpace(termoPesquisado)
                ? "Nenhum registro encontrado para o filtro selecionado."
                : $"Nenhum registro encontrado para: '{termoPesquisado}'";

            ResultadosStack.Children.Add(new TextBlock
            {
                Text = msg,
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 14,
                Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#66756e")),
                HorizontalAlignment = HorizontalAlignment.Center,
                Margin = new Thickness(0, 24, 0, 0)
            });
        }
        else
        {
            ExibirResultadosPagina();
        }
    }

    private void ExibirResultadosPagina()
    {
        if (_btnCarregarMais != null)
        {
            ResultadosStack.Children.Remove(_btnCarregarMais);
            _btnCarregarMais = null;
        }

        var fatia = _resultadosBusca.Skip(_indiceResultado).Take(ResultadosPorPagina).ToList();
        foreach (var reg in fatia)
        {
            ResultadosStack.Children.Add(CriarCartaoResultado(reg));
        }

        _indiceResultado += fatia.Count;

        if (_indiceResultado < _resultadosBusca.Count)
        {
            int restantes = _resultadosBusca.Count - _indiceResultado;
            _btnCarregarMais = new Button
            {
                Content = $"Carregar Mais ({restantes} restantes)",
                Style = (Style)FindResource("PrimaryButton"),
                Width = 220,
                HorizontalAlignment = HorizontalAlignment.Center,
                Margin = new Thickness(0, 14, 0, 18)
            };
            _btnCarregarMais.Click += (_, _) => ExibirResultadosPagina();
            ResultadosStack.Children.Add(_btnCarregarMais);
        }
    }

    private UIElement CriarCartaoResultado(NotaFiscalRegistro reg)
    {
        var primaryBrush = (Brush)FindResource("BrushPrimary");
        var textBrush = (Brush)FindResource("BrushText");
        var mutedBrush = (Brush)FindResource("BrushTextMuted");
        var segoe = new FontFamily("Segoe UI");

        var card = new Border
        {
            Background = Brushes.White,
            BorderBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#dfe7e3")),
            BorderThickness = new Thickness(1),
            CornerRadius = new CornerRadius(10),
            Padding = new Thickness(16, 12, 16, 12),
            Margin = new Thickness(4, 4, 4, 10),
            Effect = (System.Windows.Media.Effects.Effect)FindResource("CardShadow")
        };

        var mainStack = new StackPanel();

        // Cabeçalho do Card
        var headerGrid = new Grid { Margin = new Thickness(0, 0, 0, 8) };
        headerGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        headerGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

        var lblForn = new TextBlock
        {
            Text = $"🏢 {reg.Fornecedor}",
            FontFamily = segoe,
            FontSize = 15,
            FontWeight = FontWeights.Bold,
            Foreground = primaryBrush,
            TextTrimming = TextTrimming.CharacterEllipsis,
            VerticalAlignment = VerticalAlignment.Center
        };
        Grid.SetColumn(lblForn, 0);

        var badgeAba = new Border
        {
            Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#edf4f0")),
            BorderBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#d5e3dc")),
            BorderThickness = new Thickness(1),
            CornerRadius = new CornerRadius(5),
            Padding = new Thickness(8, 3, 8, 3),
            Margin = new Thickness(8, 0, 0, 0),
            Child = new TextBlock
            {
                Text = $"Aba: {reg.SheetName}",
                FontFamily = segoe,
                FontSize = 11,
                FontWeight = FontWeights.SemiBold,
                Foreground = mutedBrush
            }
        };
        Grid.SetColumn(badgeAba, 1);

        headerGrid.Children.Add(lblForn);
        headerGrid.Children.Add(badgeAba);
        mainStack.Children.Add(headerGrid);

        // Corpo (Coluna Esquerda + Coluna Direita)
        var bodyGrid = new Grid { Margin = new Thickness(0, 0, 0, 8) };
        bodyGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1.25, GridUnitType.Star) });
        bodyGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });

        var colEsq = new StackPanel();
        colEsq.Children.Add(new TextBlock
        {
            Text = $"📄 NF: {reg.NotaFiscal}   |   Emissão: {reg.DataEmissao}",
            FontFamily = segoe,
            FontSize = 13,
            FontWeight = FontWeights.Bold,
            Foreground = textBrush
        });
        colEsq.Children.Add(new TextBlock
        {
            Text = $"🔑 Chave: {reg.ChaveAcesso}",
            FontFamily = segoe,
            FontSize = 11.5,
            Foreground = mutedBrush,
            Margin = new Thickness(0, 3, 0, 0)
        });
        colEsq.Children.Add(new TextBlock
        {
            Text = $"📦 Volumes: {reg.QtdVolumes}   |   Espécie: {reg.Especie}",
            FontFamily = segoe,
            FontSize = 12,
            Foreground = textBrush,
            Margin = new Thickness(0, 5, 0, 0)
        });
        if (reg.TemValor)
        {
            colEsq.Children.Add(new TextBlock
            {
                Text = $"💰 Valor: {reg.ValorFormatado}",
                FontFamily = segoe,
                FontSize = 12.5,
                FontWeight = FontWeights.Bold,
                Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#219653")),
                Margin = new Thickness(0, 4, 0, 0)
            });
        }
        Grid.SetColumn(colEsq, 0);

        var colDir = new StackPanel { HorizontalAlignment = HorizontalAlignment.Right };
        colDir.Children.Add(new TextBlock
        {
            Text = $"👤 Recebido por: {reg.Colaborador}",
            FontFamily = segoe,
            FontSize = 12,
            FontWeight = FontWeights.SemiBold,
            Foreground = textBrush,
            HorizontalAlignment = HorizontalAlignment.Right
        });
        colDir.Children.Add(new TextBlock
        {
            Text = $"📅 {reg.DataRecebimento} às {reg.HorarioRecebimento}",
            FontFamily = segoe,
            FontSize = 12,
            Foreground = mutedBrush,
            HorizontalAlignment = HorizontalAlignment.Right,
            Margin = new Thickness(0, 2, 0, 0)
        });
        if (reg.TemOc)
        {
            colDir.Children.Add(new TextBlock
            {
                Text = $"OC: {reg.OrdemCompra}",
                FontFamily = segoe,
                FontSize = 11.5,
                FontWeight = FontWeights.SemiBold,
                Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#2471a3")),
                HorizontalAlignment = HorizontalAlignment.Right,
                Margin = new Thickness(0, 4, 0, 0)
            });
        }
        if (reg.TemPrazo)
        {
            colDir.Children.Add(new TextBlock
            {
                Text = $"No prazo: {reg.EntregaNoPrazo}",
                FontFamily = segoe,
                FontSize = 11.5,
                Foreground = mutedBrush,
                HorizontalAlignment = HorizontalAlignment.Right
            });
        }
        if (reg.TemTemp)
        {
            colDir.Children.Add(new TextBlock
            {
                Text = $"Temp: {reg.Temperatura}",
                FontFamily = segoe,
                FontSize = 11.5,
                Foreground = mutedBrush,
                HorizontalAlignment = HorizontalAlignment.Right
            });
        }
        if (reg.TemEntregaTotal)
        {
            colDir.Children.Add(new TextBlock
            {
                Text = $"Entrega Total: {reg.EntregaTotal}",
                FontFamily = segoe,
                FontSize = 11.5,
                Foreground = mutedBrush,
                HorizontalAlignment = HorizontalAlignment.Right
            });
        }
        if (reg.TemNaoPadrao)
        {
            colDir.Children.Add(new Border
            {
                Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#fef5e7")),
                BorderBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#f5cba7")),
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(4),
                Padding = new Thickness(7, 2, 7, 2),
                Margin = new Thickness(0, 4, 0, 0),
                HorizontalAlignment = HorizontalAlignment.Right,
                Child = new TextBlock
                {
                    Text = reg.NaoPadraoTexto,
                    FontFamily = segoe,
                    FontSize = 11,
                    FontWeight = FontWeights.SemiBold,
                    Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#d35400"))
                }
            });
        }
        Grid.SetColumn(colDir, 1);

        bodyGrid.Children.Add(colEsq);
        bodyGrid.Children.Add(colDir);
        mainStack.Children.Add(bodyGrid);

        // Banner Problema
        if (reg.TemProblema)
        {
            var probBox = new Border
            {
                Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#fff8e1")),
                BorderBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#f3d98b")),
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(6),
                Padding = new Thickness(10, 6, 10, 6),
                Margin = new Thickness(0, 2, 0, 10)
            };
            probBox.Child = new TextBlock
            {
                Text = $"⚠️ Problema: {reg.NfProblema}",
                FontFamily = segoe,
                FontSize = 12,
                FontWeight = FontWeights.Bold,
                Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#856404")),
                TextWrapping = TextWrapping.Wrap
            };
            mainStack.Children.Add(probBox);
        }

        // Separador sutil antes do rodapé
        mainStack.Children.Add(new Border
        {
            Height = 1,
            Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#eef3f0")),
            Margin = new Thickness(0, 2, 0, 8)
        });

        // Rodapé do Card
        var footer = new StackPanel
        {
            Orientation = Orientation.Horizontal,
            HorizontalAlignment = HorizontalAlignment.Right
        };

        var btnEditar = new Button
        {
            Content = "✏️ Editar",
            Style = (Style)FindResource("EditButton"),
            Width = 100,
            Height = 30,
            Margin = new Thickness(0, 0, 8, 0)
        };
        btnEditar.Click += async (_, _) =>
        {
            var editWin = new EditNoteWindow(reg, _config.Especies, _config.ExcelPath, _db) { Owner = this };
            if (editWin.ShowDialog() == true)
            {
                await RealizarConsultaAsync();
            }
        };

        var btnExcluir = new Button
        {
            Content = "🗑️ Excluir",
            Style = (Style)FindResource("DangerButton"),
            Width = 100,
            Height = 30,
            Margin = new Thickness(0, 0, 8, 0)
        };
        btnExcluir.Click += async (_, _) =>
        {
            var resp = MessageBox.Show(this,
                $"Deseja excluir permanentemente o registro da NF {reg.NotaFiscal}?",
                "Confirmar Exclusão",
                MessageBoxButton.YesNo,
                MessageBoxImage.Warning);

            if (resp == MessageBoxResult.Yes)
            {
                await ExcluirPorChaveAsync(reg.ChaveAcesso);
            }
        };

        bool pdfExiste = EncontrarCaminhoPdfLocal(reg) != null;
        var btnAbrirPdf = new Button
        {
            Content = pdfExiste ? "📄 Abrir PDF" : "⬇️ Baixar PDF",
            Style = (Style)FindResource(pdfExiste ? "PrimaryButton" : "OrangeButton"),
            Width = 128,
            Height = 30
        };
        btnAbrirPdf.Click += async (_, _) =>
        {
            if (EncontrarCaminhoPdfLocal(reg) != null)
            {
                AbrirPdfDaNota(reg);
            }
            else
            {
                await BaixarPdfNotaAsync(reg, btnAbrirPdf);
            }
        };

        footer.Children.Add(btnEditar);
        footer.Children.Add(btnExcluir);
        footer.Children.Add(btnAbrirPdf);
        mainStack.Children.Add(footer);

        card.Child = mainStack;
        return card;
    }

    private string? EncontrarCaminhoPdfLocal(NotaFiscalRegistro reg)
    {
        if (!string.IsNullOrWhiteSpace(reg.LinkPdf) && reg.LinkPdf.Contains("HYPERLINK(\"", StringComparison.OrdinalIgnoreCase))
        {
            try
            {
                string rawPath = reg.LinkPdf.Split("HYPERLINK(\"")[1].Split("\",")[0];
                string[] candidatos =
                {
                    rawPath,
                    Path.GetFullPath(Path.Combine(AppPaths.GetBaseDataDirectory(), rawPath)),
                    Path.GetFullPath(Path.Combine(Path.GetDirectoryName(_config.ExcelPath) ?? AppPaths.GetBaseDataDirectory(), rawPath))
                };

                foreach (string c in candidatos)
                {
                    if (File.Exists(c)) return c;
                }
            }
            catch { }
        }

        string chave10 = reg.ChaveAcesso.Length >= 10 ? reg.ChaveAcesso[..10] : reg.ChaveAcesso;
        string nomePdf = $"NF_{reg.NotaFiscal}_{chave10}.pdf";

        string caminhoBase = Path.GetFullPath(Path.Combine(_config.PastaPdfs, nomePdf));
        if (File.Exists(caminhoBase)) return caminhoBase;

        foreach (string mes in AppPaths.Meses)
        {
            string caminhoMes = Path.GetFullPath(Path.Combine(_config.PastaPdfs, mes, nomePdf));
            if (File.Exists(caminhoMes)) return caminhoMes;
        }

        return null;
    }

    private void AbrirPdfDaNota(NotaFiscalRegistro reg)
    {
        string? caminho = EncontrarCaminhoPdfLocal(reg);
        if (caminho != null)
        {
            Process.Start(new ProcessStartInfo(caminho) { UseShellExecute = true });
            return;
        }

        MessageBox.Show(this, "O PDF físico desta nota não foi gerado ou foi removido.", "Aviso", MessageBoxButton.OK, MessageBoxImage.Warning);
    }

    private async Task BaixarPdfNotaAsync(NotaFiscalRegistro reg, Button btnPdf)
    {
        string chave = reg.ChaveAcesso.Replace(" ", "").Trim();
        if (chave.Length != 44 || !chave.All(char.IsDigit))
        {
            MessageBox.Show(this, "Esta nota não possui uma chave de acesso válida de 44 dígitos para baixar o PDF.", "Aviso", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        btnPdf.IsEnabled = false;
        btnPdf.Content = "⏳ Baixando...";

        try
        {
            string? pdfB64 = null;

            try
            {
                await RespeitarRateLimitApiAsync();
                var (xmlString, b64Gratis) = await _api.ConsultarApiGratuitaAsync(chave);
                pdfB64 = b64Gratis;
                if (string.IsNullOrWhiteSpace(pdfB64))
                {
                    pdfB64 = await _api.ConverterXmlStringParaPdfAsync(xmlString);
                }
            }
            catch (Exception exGratis)
            {
                string apiKey = _config.ApiKeyMeuDanfe?.Trim() ?? string.Empty;
                if (!string.IsNullOrEmpty(apiKey))
                {
                    var resp = MessageBox.Show(this,
                        $"A API Gratuita não conseguiu baixar o PDF:\n{exGratis.Message}\n\nDeseja tentar baixar utilizando a API MeuDanfe (Custo: R$ 0,03)?",
                        "Baixar PDF via MeuDanfe",
                        MessageBoxButton.YesNo,
                        MessageBoxImage.Question);

                    if (resp == MessageBoxResult.Yes)
                    {
                        await RespeitarRateLimitApiAsync();
                        var (_, b64Paga) = await _api.ConsultarApiPagaAsync(chave, apiKey);
                        pdfB64 = b64Paga;
                    }
                }
                else
                {
                    throw;
                }
            }

            if (string.IsNullOrWhiteSpace(pdfB64))
            {
                MessageBox.Show(this, "Não foi possível obter o PDF desta nota fiscal.", "Aviso", MessageBoxButton.OK, MessageBoxImage.Warning);
                btnPdf.Content = "⬇️ Baixar PDF";
                btnPdf.IsEnabled = true;
                return;
            }

            string b64Limpo = pdfB64.Contains("base64,", StringComparison.OrdinalIgnoreCase)
                ? pdfB64.Split("base64,", StringSplitOptions.None)[1]
                : pdfB64;

            string mesNome = AppPaths.Meses[DateTime.Now.Month - 1];
            if (DateTime.TryParseExact(reg.DataRecebimento, new[] { "dd/MM/yy", "dd/MM/yyyy" }, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dtRec))
            {
                mesNome = AppPaths.Meses[dtRec.Month - 1];
            }

            string pastaMes = Path.Combine(_config.PastaPdfs, mesNome);
            if (!Directory.Exists(pastaMes)) Directory.CreateDirectory(pastaMes);

            string chave10 = chave.Length >= 10 ? chave[..10] : chave;
            string nomePdf = $"NF_{reg.NotaFiscal}_{chave10}.pdf";
            string caminhoAbsoluto = Path.GetFullPath(Path.Combine(pastaMes, nomePdf));

            await File.WriteAllBytesAsync(caminhoAbsoluto, Convert.FromBase64String(b64Limpo));

            string basePastaName = new DirectoryInfo(_config.PastaPdfs).Name;
            string caminhoRelativo = $@".\{basePastaName}\{mesNome}\{nomePdf}";
            string novoLink = $"=HYPERLINK(\"{caminhoRelativo}\", \"Abrir PDF\")";
            reg.LinkPdf = novoLink;

            try
            {
                await Task.Run(() => _db.AtualizarLinkPdf(_config.ExcelPath, reg.SheetName, reg.ChaveAcesso, novoLink));
            }
            catch
            {
                // Mesmo se a planilha estiver aberta no Excel, o PDF local foi salvo e pode ser aberto
            }

            btnPdf.Content = "📄 Abrir PDF";
            btnPdf.Style = (Style)FindResource("PrimaryButton");
            btnPdf.IsEnabled = true;

            Process.Start(new ProcessStartInfo(caminhoAbsoluto) { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Falha ao baixar o PDF:\n{ex.Message}", "Erro", MessageBoxButton.OK, MessageBoxImage.Error);
            btnPdf.Content = "⬇️ Baixar PDF";
            btnPdf.IsEnabled = true;
        }
    }

    private async Task ExcluirPorChaveAsync(string chaveAlvo)
    {
        try
        {
            var (encontrou, nf) = _db.ExcluirNota(_config.ExcelPath, chaveAlvo);
            if (encontrou)
            {
                string chave10 = chaveAlvo.Length >= 10 ? chaveAlvo[..10] : chaveAlvo;
                string nomePdf = $"NF_{nf}_{chave10}.pdf";

                foreach (string mes in AppPaths.Meses)
                {
                    string caminhoMes = Path.GetFullPath(Path.Combine(_config.PastaPdfs, mes, nomePdf));
                    if (File.Exists(caminhoMes))
                    {
                        try { File.Delete(caminhoMes); } catch { }
                    }
                }

                string caminhoBase = Path.GetFullPath(Path.Combine(_config.PastaPdfs, nomePdf));
                if (File.Exists(caminhoBase))
                {
                    try { File.Delete(caminhoBase); } catch { }
                }

                _chavesRegistradas.Remove(chaveAlvo);
                MessageBox.Show(this, "O registro foi excluído da planilha!", "Sucesso", MessageBoxButton.OK, MessageBoxImage.Information);
                await RealizarConsultaAsync();
            }
            else
            {
                MessageBox.Show(this, "O registro não pôde ser localizado fisicamente no arquivo.", "Erro", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }
        catch (IOException)
        {
            MessageBox.Show(this, "A planilha está aberta no Excel. Feche-a antes de continuar.", "Erro", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    // =========================================================================
    // ABA 3: RELATÓRIOS
    // =========================================================================
    private async void BtnGerarRelatorio_Click(object sender, RoutedEventArgs e)
    {
        if (DpRelIni.SelectedDate == null || DpRelFim.SelectedDate == null)
        {
            MessageBox.Show(this, "Formato de data inválido.", "Data Inválida", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        DateTime dtIni = DpRelIni.SelectedDate.Value.Date;
        DateTime dtFim = DpRelFim.SelectedDate.Value.Date;
        string colabAlvo = CmbRelColab.SelectedItem?.ToString() ?? "Todos";

        if (!File.Exists(_config.ExcelPath))
        {
            TxtRelResumo.Text = "A planilha de dados não existe.";
            TxtRelResumo.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#d9534f"));
            return;
        }

        BtnGerarRelatorio.IsEnabled = false;
        BtnGerarRelatorio.Content = "⏳ Gerando...";
        BtnExportarRelatorio.Visibility = Visibility.Collapsed;
        TxtRelResumo.Text = "⏳ Processando registros da planilha...";
        TxtRelResumo.FontFamily = new FontFamily("Segoe UI");
        TxtRelResumo.FontSize = 13.5;
        TxtRelResumo.Foreground = (Brush)FindResource("BrushTextMuted");

        try
        {
            string excelPath = _config.ExcelPath;
            var filtradas = await Task.Run(() => _db.CarregarNotasParaRelatorio(excelPath, dtIni, dtFim, colabAlvo));
            _dadosBrutosRelatorio = filtradas;

            int totalNotas = filtradas.Count;
            double valorTotal = 0.0;
            var dadosFornecedores = new Dictionary<string, int>();
            var dadosUsuarios = new Dictionary<string, int>();
            var dadosMeses = new Dictionary<string, double>();
            var dadosAtrasos = new Dictionary<string, List<string>>();

            foreach (var reg in filtradas)
            {
                string colab = AppPaths.ToTitleCasePtBr(reg.Colaborador);
                string forn = "Desconhecido";
                if (!string.IsNullOrWhiteSpace(reg.Fornecedor))
                {
                    var palavras = AppPaths.ToTitleCasePtBr(reg.Fornecedor)
                        .Split(' ', StringSplitOptions.RemoveEmptyEntries);
                    forn = palavras.Length > 0 ? string.Join(" ", palavras.Take(3)) : "Desconhecido";
                }

                double v = 0.0;
                if (NotaFiscalRegistro.TryParseDecimal(reg.ValorTotal, out decimal decVal))
                {
                    v = (double)decVal;
                }
                valorTotal += v;

                dadosFornecedores[forn] = dadosFornecedores.GetValueOrDefault(forn, 0) + 1;
                dadosUsuarios[colab] = dadosUsuarios.GetValueOrDefault(colab, 0) + 1;

                if (DateTime.TryParseExact(reg.DataRecebimento, new[] { "dd/MM/yy", "dd/MM/yyyy" }, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dtRow))
                {
                    string mesAno = $"{dtRow.Month:D2}/{dtRow.Year}";
                    dadosMeses[mesAno] = dadosMeses.GetValueOrDefault(mesAno, 0.0) + v;
                }

                if (reg.EntregaNoPrazo == "Não")
                {
                    if (!dadosAtrasos.ContainsKey(forn)) dadosAtrasos[forn] = new List<string>();
                    dadosAtrasos[forn].Add(string.IsNullOrWhiteSpace(reg.OrdemCompra) ? "S/N" : reg.OrdemCompra);
                }
            }

            var ptBr = new CultureInfo("pt-BR");
            var sb = new StringBuilder();
            sb.AppendLine($"Período: {dtIni:dd/MM/yyyy} a {dtFim:dd/MM/yyyy} | Colaborador: {colabAlvo}");
            sb.AppendLine($"Total de Notas: {totalNotas} | Valor Total: R$ {valorTotal.ToString("N2", ptBr)}");

            string tipoSelecionado = (CmbRelTipo.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "- (Padrão)";

            if (tipoSelecionado == "Taxa de Atrasos (Ranking)")
            {
                sb.AppendLine();
                sb.AppendLine("--- RANKING DE FORNECEDORES COM ATRASO ---");
                if (dadosAtrasos.Count > 0)
                {
                    foreach (var kv in dadosAtrasos.OrderByDescending(x => x.Value.Count))
                    {
                        sb.AppendLine($"Fornecedor: {kv.Key} - {kv.Value.Count} atraso(s) (OCs: {string.Join(", ", kv.Value)})");
                    }
                }
                else
                {
                    sb.AppendLine("Nenhum atraso registrado no período.");
                }
            }
            else if (tipoSelecionado == "Fornecedores (Qtd Notas)")
            {
                sb.AppendLine();
                sb.AppendLine("--- TOP 10 FORNECEDORES (QTD NOTAS) ---");
                foreach (var kv in dadosFornecedores.OrderByDescending(x => x.Value).Take(10))
                {
                    sb.AppendLine($"{kv.Key}: {kv.Value} nota(s)");
                }
            }
            else if (tipoSelecionado == "Usuários (Qtd Notas)")
            {
                sb.AppendLine();
                sb.AppendLine("--- NOTAS POR USUÁRIO ---");
                foreach (var kv in dadosUsuarios.OrderByDescending(x => x.Value))
                {
                    sb.AppendLine($"{kv.Key}: {kv.Value} nota(s)");
                }
            }
            else if (tipoSelecionado == "Valores por Mês (R$)")
            {
                sb.AppendLine();
                sb.AppendLine("--- VALORES RECEBIDOS POR MÊS ---");
                foreach (var kv in dadosMeses.OrderBy(x => DateTime.ParseExact(x.Key, "MM/yyyy", CultureInfo.InvariantCulture)))
                {
                    sb.AppendLine($"{kv.Key}: R$ {kv.Value.ToString("N2", ptBr)}");
                }
            }

            string resumoTexto = sb.ToString();
            _resumoTextoExcel = resumoTexto;

            string gerarGrafico = (CmbRelComGrafico.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Não";
            string tipoGraf = gerarGrafico == "Não" ? "Nenhum" : tipoSelecionado;

            if (_reportWindow != null && _reportWindow.IsLoaded)
            {
                _reportWindow.Close();
                _reportWindow = null;
            }

            if (totalNotas == 0)
            {
                TxtRelResumo.Text = resumoTexto;
                TxtRelResumo.FontFamily = new FontFamily("Courier New");
                TxtRelResumo.FontSize = 12;
                TxtRelResumo.Foreground = (Brush)FindResource("BrushText");
                BtnExportarRelatorio.Visibility = Visibility.Collapsed;
                return;
            }

            if (tipoGraf is "Nenhum" or "Taxa de Atrasos (Ranking)" or "- (Padrão)")
            {
                TxtRelResumo.Text = resumoTexto;
                TxtRelResumo.FontFamily = new FontFamily("Courier New");
                TxtRelResumo.FontSize = 12;
                TxtRelResumo.Foreground = (Brush)FindResource("BrushText");
                BtnExportarRelatorio.Visibility = Visibility.Visible;
            }
            else
            {
                TxtRelResumo.Text = "Relatório gerado em janela externa.";
                TxtRelResumo.FontFamily = new FontFamily("Arial");
                TxtRelResumo.FontSize = 14;
                TxtRelResumo.Foreground = (Brush)FindResource("BrushText");
                BtnExportarRelatorio.Visibility = Visibility.Collapsed;

                string tituloGraf = string.Empty;
                string corBarra = AppPaths.CorPrimaria;
                bool formatCurrency = false;
                var items = new List<ChartBarItem>();

                if (tipoGraf == "Fornecedores (Qtd Notas)")
                {
                    tituloGraf = "Top 10 Fornecedores (Quantidade de Notas)";
                    corBarra = AppPaths.CorPrimaria;
                    items = dadosFornecedores
                        .OrderByDescending(x => x.Value)
                        .Take(10)
                        .Select(x => new ChartBarItem
                        {
                            Label = x.Key,
                            Value = x.Value,
                            FormattedValue = x.Value.ToString()
                        }).ToList();
                }
                else if (tipoGraf == "Usuários (Qtd Notas)")
                {
                    tituloGraf = "Notas por Usuário";
                    corBarra = "#2980b9";
                    items = dadosUsuarios
                        .OrderByDescending(x => x.Value)
                        .Select(x => new ChartBarItem
                        {
                            Label = x.Key,
                            Value = x.Value,
                            FormattedValue = x.Value.ToString()
                        }).ToList();
                }
                else if (tipoGraf == "Valores por Mês (R$)")
                {
                    tituloGraf = "Valor Total Recebido por Mês";
                    corBarra = "#e67e22";
                    formatCurrency = true;
                    items = dadosMeses
                        .OrderBy(x => DateTime.ParseExact(x.Key, "MM/yyyy", CultureInfo.InvariantCulture))
                        .Select(x => new ChartBarItem
                        {
                            Label = x.Key,
                            Value = x.Value,
                            FormattedValue = $"R$ {x.Value.ToString("N2", ptBr)}"
                        }).ToList();
                }

                _reportWindow = new ReportWindow(
                    resumoTexto,
                    tituloGraf,
                    items,
                    corBarra,
                    formatCurrency,
                    _dadosBrutosRelatorio.Count > 0,
                    pngBytes => ExportarRelatorio(pngBytes))
                {
                    Owner = this
                };
                _reportWindow.Show();
            }
        }
        catch (Exception ex)
        {
            TxtRelResumo.Text = $"Erro ao gerar relatório:\n{ex.Message}";
            TxtRelResumo.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#d9534f"));
        }
        finally
        {
            BtnGerarRelatorio.IsEnabled = true;
            BtnGerarRelatorio.Content = "Gerar Relatório";
        }
    }

    private void BtnExportarRelatorio_Click(object sender, RoutedEventArgs e)
    {
        byte[]? pngBytes = (_reportWindow != null && _reportWindow.IsLoaded) ? _reportWindow.ObterPngGrafico() : null;
        ExportarRelatorio(pngBytes);
    }

    private void ExportarRelatorio(byte[]? graficoPngBytes)
    {
        if (_dadosBrutosRelatorio.Count == 0)
        {
            MessageBox.Show(this, "Não há dados para exportar.", "Aviso", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var dlg = new SaveFileDialog
        {
            Title = "Salvar Relatório Excel",
            DefaultExt = ".xlsx",
            FileName = $"Relatorio_NF_{DateTime.Now:dd-MM-yyyy}.xlsx",
            Filter = "Planilha Excel (*.xlsx)|*.xlsx"
        };

        if (dlg.ShowDialog(this) != true) return;

        try
        {
            _db.ExportarRelatorioExcel(dlg.FileName, _resumoTextoExcel, graficoPngBytes, _dadosBrutosRelatorio);

            var resp = MessageBox.Show(this,
                "Relatório gerado com sucesso!\nDeseja abrir o arquivo agora?",
                "Sucesso",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);

            if (resp == MessageBoxResult.Yes)
            {
                Process.Start(new ProcessStartInfo(dlg.FileName) { UseShellExecute = true });
            }
        }
        catch (IOException)
        {
            MessageBox.Show(this,
                $"O arquivo '{dlg.FileName}' está aberto no Excel.\nFeche-o e tente novamente.",
                "Erro de Permissão",
                MessageBoxButton.OK,
                MessageBoxImage.Error);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Ocorreu um erro ao exportar:\n{ex.Message}", "Erro", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }
}
