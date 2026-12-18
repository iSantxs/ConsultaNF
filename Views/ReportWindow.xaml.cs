using System;
using System.Collections.Generic;
using System.IO;
using System.Windows;
using System.Windows.Media.Imaging;
using ConsultaNF.Models;
using ConsultaNF.Services;

namespace ConsultaNF.Views;

public partial class ReportWindow : Window
{
    private readonly Action<byte[]?> _onExportExcel;

    public ReportWindow(
        string resumoTexto,
        string tituloGrafico,
        List<ChartBarItem> items,
        string barHexColor,
        bool formatCurrency,
        bool temDadosBrutos,
        Action<byte[]?> onExportExcel)
    {
        InitializeComponent();
        _onExportExcel = onExportExcel;
        AppPaths.AplicarIcone(this);

        TxtResumo.Text = resumoTexto;
        BtnExportar.Visibility = temDadosBrutos ? Visibility.Visible : Visibility.Collapsed;
        ChartControl.SetData(tituloGrafico, items, barHexColor, formatCurrency);
    }

    public byte[] ObterPngGrafico() => ChartControl.ExportToPngBytes(900, 460);

    private void BtnSair_Click(object sender, RoutedEventArgs e) => Close();

    private void BtnExportar_Click(object sender, RoutedEventArgs e)
    {
        byte[]? pngBytes = ChartControl.ExportToPngBytes(900, 460);
        _onExportExcel(pngBytes);
    }
}
