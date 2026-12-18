using System;
using System.Globalization;
using System.Threading;
using System.Windows;
using ConsultaNF.Views;

namespace ConsultaNF;

public partial class App : Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);

        var ptBr = new CultureInfo("pt-BR");
        CultureInfo.DefaultThreadCurrentCulture = ptBr;
        CultureInfo.DefaultThreadCurrentUICulture = ptBr;
        Thread.CurrentThread.CurrentCulture = ptBr;
        Thread.CurrentThread.CurrentUICulture = ptBr;

        ShutdownMode = ShutdownMode.OnExplicitShutdown;

        var loginWindow = new LoginWindow();
        bool? resultado = loginWindow.ShowDialog();

        if (resultado == true && !string.IsNullOrWhiteSpace(loginWindow.NomeColaborador))
        {
            var mainWindow = new MainWindow(loginWindow.NomeColaborador);
            if (!mainWindow.InicializadoComSucesso)
            {
                Shutdown();
                return;
            }
            MainWindow = mainWindow;
            ShutdownMode = ShutdownMode.OnMainWindowClose;
            mainWindow.Show();
        }
        else
        {
            Shutdown();
        }
    }
}
