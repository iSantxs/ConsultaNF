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

public partial class EditNoteWindow : Window
{
    private readonly NotaFiscalRegistro _original;
    private readonly string _excelPath;
    private readonly ExcelDatabaseService _db;
    private readonly List<string> _listaOcs = new();

    public EditNoteWindow(
        NotaFiscalRegistro nota,
        IEnumerable<string> especies,
        string excelPath,
        ExcelDatabaseService db)
    {
        InitializeComponent();
        _original = nota;
        _excelPath = excelPath;
        _db = db;
        AppPaths.AplicarIcone(this);

        CmbEspecie.ItemsSource = especies.ToList();

        TxtFornecedor.Text = nota.Fornecedor;
        TxtNf.Text = nota.NotaFiscal;
        TxtEmissao.Text = nota.DataEmissao;
        if (CmbEspecie.Items.Contains(nota.Especie))
        {
            CmbEspecie.SelectedItem = nota.Especie;
        }
        TxtVolumes.Text = nota.QtdVolumes;
        TxtValor.Text = nota.ValorTotal;

        if (!string.IsNullOrWhiteSpace(nota.OrdemCompra) && nota.OrdemCompra != "S/N")
        {
            _listaOcs.AddRange(nota.OrdemCompra.Split(',').Select(x => x.Trim()).Where(x => !string.IsNullOrEmpty(x)));
        }
        LblOcs.Text = _listaOcs.Count > 0 ? $"OCs: {string.Join(", ", _listaOcs)}" : "OCs: Nenhuma";

        SelecionarComboItem(CmbPrazo, nota.EntregaNoPrazo);

        if (nota.Temperatura.Contains("Não se aplica", StringComparison.OrdinalIgnoreCase))
        {
            SelecionarComboItem(CmbTemp, "Não se aplica");
        }
        else if (nota.Temperatura.Contains("Sim", StringComparison.OrdinalIgnoreCase))
        {
            SelecionarComboItem(CmbTemp, "Sim");
            TxtTempValor.Visibility = Visibility.Visible;
            var m = Regex.Match(nota.Temperatura, @"\((.*?)\)");
            if (m.Success) TxtTempValor.Text = m.Groups[1].Value;
        }
        else if (nota.Temperatura.Contains("Não", StringComparison.OrdinalIgnoreCase))
        {
            SelecionarComboItem(CmbTemp, "Não");
            TxtTempValor.Visibility = Visibility.Visible;
            var m = Regex.Match(nota.Temperatura, @"\((.*?)\)");
            if (m.Success) TxtTempValor.Text = m.Groups[1].Value;
        }

        SelecionarComboItem(CmbEntregaTotal, nota.EntregaTotal);

        if (!string.IsNullOrWhiteSpace(nota.SetorDestino) || !string.IsNullOrWhiteSpace(nota.ClasseProduto))
        {
            ChkNaoPadrao.IsChecked = true;
            PanelNaoPadrao.Visibility = Visibility.Visible;
            TxtSetor.Text = nota.SetorDestino;
            TxtClasse.Text = nota.ClasseProduto;
        }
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

    private void BtnSalvar_Click(object sender, RoutedEventArgs e)
    {
        try
        {
            string tVal = (CmbTemp.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? string.Empty;
            string tempFinal;
            if (tVal is "Sim" or "Não")
            {
                string tv = TxtTempValor.Text.Trim();
                tempFinal = !string.IsNullOrEmpty(tv) ? $"{tVal} ({tv})" : tVal;
            }
            else
            {
                tempFinal = tVal;
            }

            string setorFinal = ChkNaoPadrao.IsChecked == true ? TxtSetor.Text.Trim().ToUpperInvariant() : string.Empty;
            string classeFinal = ChkNaoPadrao.IsChecked == true ? AppPaths.ToTitleCasePtBr(TxtClasse.Text) : string.Empty;

            var atualizada = new NotaFiscalRegistro
            {
                Fornecedor = AppPaths.ToTitleCasePtBr(TxtFornecedor.Text),
                NotaFiscal = TxtNf.Text.Trim(),
                DataEmissao = TxtEmissao.Text.Trim(),
                Especie = CmbEspecie.SelectedItem?.ToString()?.Trim() ?? string.Empty,
                QtdVolumes = TxtVolumes.Text.Trim(),
                ValorTotal = TxtValor.Text.Trim(),
                OrdemCompra = _listaOcs.Count > 0 ? string.Join(", ", _listaOcs) : TxtOc.Text.Trim(),
                EntregaNoPrazo = (CmbPrazo.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? string.Empty,
                Temperatura = tempFinal,
                EntregaTotal = (CmbEntregaTotal.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? string.Empty,
                SetorDestino = setorFinal,
                ClasseProduto = classeFinal
            };

            _db.EditarNota(_excelPath, _original.SheetName, _original.ChaveAcesso, atualizada);

            MessageBox.Show(this, "Nota atualizada com sucesso!", "Sucesso", MessageBoxButton.OK, MessageBoxImage.Information);
            DialogResult = true;
            Close();
        }
        catch (IOException)
        {
            MessageBox.Show(this, "A planilha está aberta no Excel.\nFeche a planilha e tente novamente.", "Erro de Permissão", MessageBoxButton.OK, MessageBoxImage.Error);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Falha ao salvar edição:\n{ex.Message}", "Erro", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }
}
