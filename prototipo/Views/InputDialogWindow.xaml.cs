using System;
using System.IO;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media.Imaging;
using ConsultaNF.Services;

namespace ConsultaNF.Views;

public partial class InputDialogWindow : Window
{
    public string InputText { get; private set; } = string.Empty;

    public InputDialogWindow(string title, string prompt)
    {
        InitializeComponent();
        Title = title;
        TxtPrompt.Text = prompt;
        AppPaths.AplicarIcone(this);

        Loaded += (_, _) => TxtInput.Focus();
    }

    private void TxtInput_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            Confirmar();
        }
        else if (e.Key == Key.Escape)
        {
            DialogResult = false;
            Close();
        }
    }

    private void BtnOk_Click(object sender, RoutedEventArgs e) => Confirmar();

    private void BtnCancelar_Click(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
        Close();
    }

    private void Confirmar()
    {
        InputText = TxtInput.Text.Trim();
        DialogResult = true;
        Close();
    }
}
