using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media.Imaging;
using ConsultaNF.Models;
using ConsultaNF.Services;

namespace ConsultaNF.Views;

public partial class ManualEntryWindow : Window
{
    private readonly Func<string, bool> _verificarDuplicidade;
    private readonly List<string> _listaOcs = new();

    public string Chave { get; private set; } = string.Empty;
    public string Fornecedor { get; private set; } = string.Empty;
    public string NumeroNf { get; private set; } = string.Empty;
    public string DataEmissao { get; private set; } = string.Empty;
    public string Especie { get; private set; } = string.Empty;
    public string QtdVolumes { get; private set; } = string.Empty;
    public string ValorTotal { get; private set; } = string.Empty;
    public string OrdemCompra { get; private set; } = string.Empty;
    public string EntregaNoPrazo { get; private set; } = "Antecipado";
    public string TemperaturaTipo { get; private set; } = "Não se aplica";
    public string TemperaturaValor { get; private set; } = string.Empty;
    public string EntregaTotal { get; private set; } = "Sim";
    public bool IsNaoPadrao { get; private set; }
    public string Setor { get; private set; } = string.Empty;
    public string Classe { get; private set; } = string.Empty;
    public bool TemProblema { get; private set; }
    public string TextoProblema { get; private set; } = string.Empty;

    public ManualEntryWindow(
        IEnumerable<string> especies,
        Func<string, bool> verificarDuplicidade,
        string chave = "",
        string nf = "",
        string fornecedor = "",
        string dataEmissao = "",
        string qvol = "",
        string valor = "")
    {
        InitializeComponent();
        _verificarDuplicidade = verificarDuplicidade;
        AppPaths.AplicarIcone(this);

        CmbEspecie.ItemsSource = especies.ToList();
        CmbEspecie.SelectedIndex = -1;

        TxtChave.Text = chave;
        TxtFornecedor.Text = fornecedor;
        TxtNf.Text = nf;
        TxtEmissao.Text = dataEmissao;
        TxtVolumes.Text = qvol;
        TxtValor.Text = valor;

        Loaded += (_, _) =>
        {
            if (string.IsNullOrWhiteSpace(chave))
                TxtChave.Focus();
            else
                TxtVolumes.Focus();
        };
    }

    private void OnlyDigits_PreviewTextInput(object sender, TextCompositionEventArgs e)
    {
        e.Handled = !e.Text.All(char.IsDigit);
    }

    private void OnlyDigits_Pasting(object sender, DataObjectPastingEventArgs e)
    {
        if (e.DataObject.GetDataPresent(typeof(string)))
        {
            string text = (string)e.DataObject.GetData(typeof(string))!;
            if (!text.All(char.IsDigit)) e.CancelCommand();
        }
        else
        {
            e.CancelCommand();
        }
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
        else
        {
            e.CancelCommand();
        }
    }

    private void TxtChave_KeyDown(object sender, KeyEventArgs e) { if (e.Key == Key.Enter) TxtFornecedor.Focus(); }
    private void TxtFornecedor_KeyDown(object sender, KeyEventArgs e) { if (e.Key == Key.Enter) TxtNf.Focus(); }
    private void TxtNf_KeyDown(object sender, KeyEventArgs e) { if (e.Key == Key.Enter) TxtEmissao.Focus(); }
    private void TxtEmissao_KeyDown(object sender, KeyEventArgs e) { if (e.Key == Key.Enter) TxtVolumes.Focus(); }
    private void TxtVolumes_KeyDown(object sender, KeyEventArgs e) { if (e.Key == Key.Enter) TxtValor.Focus(); }
    private void TxtValor_KeyDown(object sender, KeyEventArgs e) { if (e.Key == Key.Enter) Confirmar(); }

    private void TxtOc_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            AdicionarOc();
            e.Handled = true;
        }
    }

    private void BtnAddOc_Click(object sender, RoutedEventArgs e) => AdicionarOc();

    private void AdicionarOc()
    {
        string nova = TxtOc.Text.Trim();
        if (!string.IsNullOrEmpty(nova))
        {
            _listaOcs.Add(nova);
            TxtOc.Text = string.Empty;
            LblOcs.Text = $"OCs: {string.Join(", ", _listaOcs)}";
        }
    }

    private void BtnClearOc_Click(object sender, RoutedEventArgs e)
    {
        _listaOcs.Clear();
        LblOcs.Text = "OCs: Nenhuma";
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
                TextoProblema = dlg.InputText.ToUpperInvariant();
            }
            else
            {
                ChkProblema.IsChecked = false;
                TextoProblema = string.Empty;
            }
        }
        else
        {
            TextoProblema = string.Empty;
        }
    }

    private void BtnConfirmar_Click(object sender, RoutedEventArgs e) => Confirmar();

    private void Confirmar()
    {
        string cText = TxtChave.Text.Replace(" ", "").Trim();
        string fText = AppPaths.ToTitleCasePtBr(TxtFornecedor.Text);
        string nText = TxtNf.Text.Trim();
        string emiText = TxtEmissao.Text.Trim();
        string eText = CmbEspecie.SelectedItem?.ToString()?.Trim() ?? string.Empty;
        string vText = TxtVolumes.Text.Trim();
        string ocText = _listaOcs.Count > 0 ? string.Join(", ", _listaOcs) : TxtOc.Text.Trim();
        string prazoText = (CmbPrazo.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Antecipado";
        string tempTipo = (CmbTemp.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Não se aplica";
        string tempVal = TxtTempValor.Text.Trim();
        string entregaText = (CmbEntregaTotal.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Sim";
        bool np = ChkNaoPadrao.IsChecked == true;
        string setorText = TxtSetor.Text.Trim();
        string classeText = TxtClasse.Text.Trim();

        string valNormalized = NotaFiscalRegistro.NormalizeDecimalForStorage(TxtValor.Text);

        if (cText.Length != 44 || !cText.All(char.IsDigit))
        {
            MessageBox.Show(this, "A chave de acesso deve conter 44 números.", "Aviso", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        if (!AppPaths.ValidarChaveAcessoMod11(cText))
        {
            var respMod = MessageBox.Show(this,
                "O dígito verificador (Módulo 11) desta chave não confere.\nDeseja corrigir antes de salvar?\n\n(Clique em 'Não' para manter assim mesmo)",
                "Atenção - Chave de Acesso",
                MessageBoxButton.YesNo,
                MessageBoxImage.Warning);
            if (respMod == MessageBoxResult.Yes)
            {
                TxtChave.Focus();
                return;
            }
        }

        if (string.IsNullOrEmpty(fText) || string.IsNullOrEmpty(nText) || string.IsNullOrEmpty(emiText) || string.IsNullOrEmpty(vText) || string.IsNullOrEmpty(valNormalized))
        {
            MessageBox.Show(this, "Preencha todos os campos obrigatórios (Fornecedor, NF, Emissão, Volumes, Valor).", "Aviso", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        if (string.IsNullOrEmpty(eText) || eText == "Selecione...")
        {
            MessageBox.Show(this, "Selecione uma Espécie válida.", "Aviso", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        if (!int.TryParse(vText, out int qtdVol) || qtdVol <= 0)
        {
            MessageBox.Show(this, "O campo 'Qtd. Volumes' deve conter um número maior que zero.", "Dados Inválidos", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        if (!NotaFiscalRegistro.TryParseDecimal(valNormalized, out _))
        {
            MessageBox.Show(this, "O campo 'Valor Total' deve ser um número válido.", "Dados Inválidos", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        if (_verificarDuplicidade(cText))
        {
            MessageBox.Show(this, "ATENÇÃO! Esta chave já foi registrada no sistema.", "Duplicidade", MessageBoxButton.OK, MessageBoxImage.Error);
            return;
        }

        Chave = cText;
        Fornecedor = fText;
        NumeroNf = nText;
        DataEmissao = emiText;
        Especie = eText;
        QtdVolumes = vText;
        ValorTotal = valNormalized;
        OrdemCompra = ocText;
        EntregaNoPrazo = prazoText;
        TemperaturaTipo = tempTipo;
        TemperaturaValor = tempVal;
        EntregaTotal = entregaText;
        IsNaoPadrao = np;
        Setor = setorText;
        Classe = classeText;
        TemProblema = ChkProblema.IsChecked == true;

        DialogResult = true;
        Close();
    }
}
