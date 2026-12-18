using System;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using ConsultaNF.Models;
using ConsultaNF.Services;
using Microsoft.Win32;

namespace ConsultaNF.Views;

public partial class SettingsWindow : Window
{
    private readonly AppConfig _config;
    private readonly ConfigService _configService;
    private readonly Action _onExcelChanged;
    private readonly Action _onEspeciesChanged;

    public SettingsWindow(AppConfig config, ConfigService configService, Action onExcelChanged, Action onEspeciesChanged)
    {
        InitializeComponent();
        _config = config;
        _configService = configService;
        _onExcelChanged = onExcelChanged;
        _onEspeciesChanged = onEspeciesChanged;

        AppPaths.AplicarIcone(this);

        TxtExcelPath.Text = _config.ExcelPath;
        TxtApiKey.Text = _config.ApiKeyMeuDanfe;
        AtualizarListaEspecies();
    }

    private void BtnAlterarExcel_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog
        {
            Title = "Mudar Planilha Alvo",
            Filter = "Arquivos Excel (*.xlsx)|*.xlsx"
        };

        if (dlg.ShowDialog(this) == true)
        {
            _config.ExcelPath = dlg.FileName;
            TxtExcelPath.Text = _config.ExcelPath;
            _configService.Salvar(_config);
            _onExcelChanged();

            MessageBox.Show(this,
                $"O sistema agora está lendo e salvando em:\n{_config.ExcelPath}",
                "Sucesso",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
    }

    private void BtnSalvarApiKey_Click(object sender, RoutedEventArgs e)
    {
        _config.ApiKeyMeuDanfe = TxtApiKey.Text.Trim();
        _configService.Salvar(_config);

        MessageBox.Show(this,
            "Chave de API do MeuDanfe salva com sucesso!",
            "Salvo",
            MessageBoxButton.OK,
            MessageBoxImage.Information);
    }

    private void AtualizarListaEspecies()
    {
        EspeciesStack.Children.Clear();

        foreach (string esp in _config.Especies)
        {
            var grid = new Grid { Margin = new Thickness(0, 2, 0, 2) };
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            var lbl = new TextBlock
            {
                Text = esp,
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 13,
                Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#24302b")),
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(6, 0, 6, 0)
            };
            Grid.SetColumn(lbl, 0);

            string espCopy = esp;
            var btnDel = new Button
            {
                Content = "X",
                Style = (Style)FindResource("DangerButton"),
                Width = 30,
                Height = 26,
                Padding = new Thickness(0),
                Margin = new Thickness(5, 0, 5, 0)
            };
            btnDel.Click += (_, _) =>
            {
                _config.Especies.Remove(espCopy);
                _configService.Salvar(_config);
                _onEspeciesChanged();
                AtualizarListaEspecies();
            };
            Grid.SetColumn(btnDel, 1);

            grid.Children.Add(lbl);
            grid.Children.Add(btnDel);
            EspeciesStack.Children.Add(grid);
        }
    }

    private void TxtNovaEspecie_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter) AdicionarEspecie();
    }

    private void BtnAdicionarEspecie_Click(object sender, RoutedEventArgs e) => AdicionarEspecie();

    private void AdicionarEspecie()
    {
        string val = TxtNovaEspecie.Text.Trim();
        if (!string.IsNullOrEmpty(val) && !_config.Especies.Contains(val))
        {
            _config.Especies.Add(val);
            _configService.Salvar(_config);
            _onEspeciesChanged();
            AtualizarListaEspecies();
            TxtNovaEspecie.Text = string.Empty;
        }
    }
}
