using System;
using System.IO;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media.Imaging;
using ConsultaNF.Models;
using ConsultaNF.Services;

namespace ConsultaNF.Views;

public partial class LoginWindow : Window
{
    private readonly ConfigService _configService = new();
    private AppConfig _config;

    public string NomeColaborador { get; private set; } = string.Empty;

    public LoginWindow()
    {
        InitializeComponent();
        AppPaths.AplicarIcone(this);

        _config = _configService.Carregar();
        PreencherUsuarios();

        Loaded += (_, _) => ComboUsuarios.Focus();
    }

    private void PreencherUsuarios()
    {
        ComboUsuarios.ItemsSource = null;
        ComboUsuarios.ItemsSource = _config.Usuarios;

        if (!string.IsNullOrWhiteSpace(_config.UltimoUsuario) && _config.Usuarios.Contains(_config.UltimoUsuario))
        {
            ComboUsuarios.SelectedItem = _config.UltimoUsuario;
        }
        else if (_config.Usuarios.Count > 0)
        {
            ComboUsuarios.SelectedIndex = 0;
        }
        else
        {
            ComboUsuarios.SelectedIndex = -1;
        }
    }

    private void ComboUsuarios_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            ConfirmarLogin();
        }
    }

    private void BtnEntrar_Click(object sender, RoutedEventArgs e) => ConfirmarLogin();

    private void BtnGerenciarUsuarios_Click(object sender, RoutedEventArgs e)
    {
        var pop = new ManageUsersWindow(_config.Usuarios, () =>
        {
            _configService.Salvar(_config);
            string? selecionadoAtual = ComboUsuarios.SelectedItem as string;
            PreencherUsuarios();
            if (!string.IsNullOrWhiteSpace(selecionadoAtual) && _config.Usuarios.Contains(selecionadoAtual))
            {
                ComboUsuarios.SelectedItem = selecionadoAtual;
            }
            else if (_config.Usuarios.Count > 0)
            {
                ComboUsuarios.SelectedIndex = 0;
            }
            else
            {
                ComboUsuarios.SelectedIndex = -1;
            }
        })
        {
            Owner = this
        };
        pop.ShowDialog();
    }

    private void ConfirmarLogin()
    {
        string nome = (ComboUsuarios.SelectedItem as string ?? string.Empty).Trim();
        if (nome.Length < 3)
        {
            MessageBox.Show(this,
                "Por favor, selecione um colaborador válido para continuar.\nCaso precise cadastrar alguém novo, utilize o botão ⚙️ no canto inferior esquerdo.",
                "Aviso",
                MessageBoxButton.OK,
                MessageBoxImage.Warning);
            return;
        }

        _config.UltimoUsuario = nome;
        _configService.Salvar(_config);

        NomeColaborador = nome;
        DialogResult = true;
        Close();
    }
}
