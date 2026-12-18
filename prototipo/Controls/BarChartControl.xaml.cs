using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;
using ConsultaNF.Models;

namespace ConsultaNF.Controls;

public partial class BarChartControl : UserControl
{
    private List<ChartBarItem> _items = new();
    private Color _barColor = (Color)ColorConverter.ConvertFromString("#008a4f");
    private bool _formatCurrency;

    public BarChartControl()
    {
        InitializeComponent();
    }

    public void SetData(string titulo, List<ChartBarItem> items, string barHexColor, bool formatCurrency = false)
    {
        TxtTitulo.Text = titulo;
        _items = items ?? new List<ChartBarItem>();
        _barColor = (Color)ColorConverter.ConvertFromString(barHexColor);
        _formatCurrency = formatCurrency;
        Redraw();
    }

    private void ChartCanvas_SizeChanged(object sender, SizeChangedEventArgs e)
    {
        Redraw();
    }

    private void Redraw()
    {
        ChartCanvas.Children.Clear();

        double width = ChartCanvas.ActualWidth;
        double height = ChartCanvas.ActualHeight;
        if (width <= 80 || height <= 80 || _items.Count == 0)
            return;

        double leftMargin = _formatCurrency ? 85 : 50;
        double rightMargin = 20;
        double topMargin = 25;
        double bottomMargin = 105;

        double plotWidth = Math.Max(40, width - leftMargin - rightMargin);
        double plotHeight = Math.Max(40, height - topMargin - bottomMargin);

        double maxValue = _items.Max(i => i.Value);
        if (maxValue <= 0) maxValue = 1;
        double maxAxis = maxValue * 1.15;

        var axisBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#CCCCCC"));
        var gridBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#EEEEEE"));
        var labelBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#555555"));
        var barBrush = new SolidColorBrush(_barColor);

        // Linhas horizontais de grade e eixo Y (5 divisões)
        int steps = 5;
        for (int i = 0; i <= steps; i++)
        {
            double frac = (double)i / steps;
            double y = topMargin + plotHeight - (frac * plotHeight);
            double tickVal = frac * maxAxis;

            var gridLine = new Line
            {
                X1 = leftMargin,
                Y1 = y,
                X2 = leftMargin + plotWidth,
                Y2 = y,
                Stroke = i == 0 ? axisBrush : gridBrush,
                StrokeThickness = 1
            };
            ChartCanvas.Children.Add(gridLine);

            string tickText = _formatCurrency
                ? $"R$ {tickVal.ToString("N0", new CultureInfo("pt-BR"))}"
                : tickVal.ToString("0.#", CultureInfo.InvariantCulture);

            var tbTick = new TextBlock
            {
                Text = tickText,
                FontSize = 10,
                Foreground = labelBrush,
                TextAlignment = TextAlignment.Right,
                Width = leftMargin - 8
            };
            Canvas.SetLeft(tbTick, 0);
            Canvas.SetTop(tbTick, y - 7);
            ChartCanvas.Children.Add(tbTick);
        }

        // Eixo Y vertical
        ChartCanvas.Children.Add(new Line
        {
            X1 = leftMargin,
            Y1 = topMargin,
            X2 = leftMargin,
            Y2 = topMargin + plotHeight,
            Stroke = axisBrush,
            StrokeThickness = 1
        });

        // Barras
        int n = _items.Count;
        double slotWidth = plotWidth / n;
        double barWidth = Math.Min(65, slotWidth * 0.62);

        for (int i = 0; i < n; i++)
        {
            var item = _items[i];
            double barHeight = Math.Max(2, (item.Value / maxAxis) * plotHeight);
            double x = leftMargin + i * slotWidth + (slotWidth - barWidth) / 2.0;
            double y = topMargin + plotHeight - barHeight;

            var rect = new Rectangle
            {
                Width = barWidth,
                Height = barHeight,
                Fill = barBrush,
                RadiusX = 3,
                RadiusY = 3,
                ToolTip = $"{item.Label}: {item.FormattedValue}"
            };
            Canvas.SetLeft(rect, x);
            Canvas.SetTop(rect, y);
            ChartCanvas.Children.Add(rect);

            // Valor em cima da barra
            var tbVal = new TextBlock
            {
                Text = item.FormattedValue,
                FontSize = 10,
                FontWeight = FontWeights.SemiBold,
                Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#333333")),
                TextAlignment = TextAlignment.Center
            };
            tbVal.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            Canvas.SetLeft(tbVal, x + (barWidth / 2.0) - (tbVal.DesiredSize.Width / 2.0));
            Canvas.SetTop(tbVal, Math.Max(2, y - 16));
            ChartCanvas.Children.Add(tbVal);

            // Rótulo no eixo X (rotacionado 35°)
            string shortLabel = item.Label.Length > 22 ? item.Label[..20] + "…" : item.Label;
            var tbX = new TextBlock
            {
                Text = shortLabel,
                FontSize = 10,
                Foreground = labelBrush,
                ToolTip = item.Label,
                RenderTransformOrigin = new Point(1, 0),
                RenderTransform = new RotateTransform(-35)
            };
            tbX.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            Canvas.SetLeft(tbX, x + (barWidth / 2.0) - tbX.DesiredSize.Width);
            Canvas.SetTop(tbX, topMargin + plotHeight + 8);
            ChartCanvas.Children.Add(tbX);
        }
    }

    public byte[] ExportToPngBytes(int width = 900, int height = 460)
    {
        var exportControl = new BarChartControl
        {
            Width = width,
            Height = height
        };
        exportControl.SetData(TxtTitulo.Text, _items, _barColor.ToString(), _formatCurrency);

        exportControl.Measure(new Size(width, height));
        exportControl.Arrange(new Rect(0, 0, width, height));
        exportControl.UpdateLayout();

        var rtb = new RenderTargetBitmap(width, height, 96, 96, PixelFormats.Pbgra32);
        rtb.Render(exportControl);

        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(rtb));

        using var ms = new MemoryStream();
        encoder.Save(ms);
        return ms.ToArray();
    }
}
