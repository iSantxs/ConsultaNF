using System;
using System.Collections.Generic;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using ConsultaNF.Services;

namespace ConsultaNF.Views;

public partial class ManageUsersWindow : Window
{
    private readonly List<string> _usuarios;
    private readonly Action _onUpdated;

    public ManageUsersWindow(List<string> usuarios, Action onUpdated)
    {
        InitializeComponent();
        _usuarios = usuarios;
        _onUpdated = onUpdated;

        AppPaths.AplicarIcone(this);

        AtualizarLista();
    }

    private void AtualizarLista()
    {
        UsersStack.Children.Clear();

        foreach (string usr in _usuarios)
        {
            var card = new Border
            {
                Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#f7faf8")),
                BorderBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#e2e9e5")),
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(6),
                Margin = new Thickness(0, 2, 0, 5),
                Padding = new Thickness(10, 6, 6, 6)
            };

            var grid = new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            var lbl = new TextBlock
            {
                Text = usr,
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 13,
                Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#24302b")),
                VerticalAlignment = VerticalAlignment.Center
            };
            Grid.SetColumn(lbl, 0);

            string userCopy = usr;
            var btnDel = new Button
            {
                Content = "X",
                Style = (Style)FindResource("DangerButton"),
                Width = 30,
                Height = 24,
                Padding = new Thickness(0)
            };
            btnDel.Click += (_, _) =>
            {
                _usuarios.Remove(userCopy);
                _onUpdated();
                AtualizarLista();
            };
            Grid.SetColumn(btnDel, 1);

            grid.Children.Add(lbl);
            grid.Children.Add(btnDel);
            card.Child = grid;
            UsersStack.Children.Add(card);
        }
    }

    private void BtnAdicionar_Click(object sender, RoutedEventArgs e) => AdicionarUsuario();

    private void TxtNovoUsuario_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter) AdicionarUsuario();
    }

    private void AdicionarUsuario()
    {
        string nome = AppPaths.ToTitleCasePtBr(TxtNovoUsuario.Text);
        if (!string.IsNullOrWhiteSpace(nome) && !_usuarios.Contains(nome))
        {
            _usuarios.Add(nome);
            _onUpdated();
            TxtNovoUsuario.Text = string.Empty;
            AtualizarLista();
        }
    }
}
