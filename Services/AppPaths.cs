using System;
using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Media.Imaging;

namespace ConsultaNF.Services;

public static class AppPaths
{
    public const string CorFundo = "#f4f7f6";
    public const string CorSuperficie = "#ffffff";
    public const string CorPrimaria = "#008a4f";
    public const string CorPrimariaHover = "#006237";
    public const string CorTexto = "#333333";
    public const string CorTextoSecundario = "#777777";
    public const string CorMarcaDagua = "#c8d1cc";

    public static readonly string[] Meses =
    {
        "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
        "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"
    };

    public static readonly string[] CabecalhosExcel =
    {
        "DATA REC.", "COLABORADOR", "FORNECEDOR", "NOTA FISCAL", "DATA EMISSÃO",
        "CHAVE DE ACESSO", "ESPECIE", "QTD VOL.", "VALOR TOTAL", "HORÁRIO REC.",
        "NF PROBLEMA", "LINK PDF", "ORDEM DE COMPRA", "ENTREGA NO PRAZO",
        "TEMPERATURA", "ENTREGA TOTAL", "SETOR DESTINO", "CLASSE PRODUTO"
    };

    public static string ObterAbaMesAtual()
    {
        var agora = DateTime.Now;
        return $"{Meses[agora.Month - 1]}-{agora.Year}";
    }

    public static string GetBaseDataDirectory()
    {
        string baseDir = AppContext.BaseDirectory;
        // Quando executado via dotnet run / Visual Studio em bin\Debug\net8.0-windows\, sobe até a pasta do projeto (prototipo)
        string normalized = baseDir.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        if (normalized.Contains($"{Path.DirectorySeparatorChar}bin{Path.DirectorySeparatorChar}", StringComparison.OrdinalIgnoreCase))
        {
            DirectoryInfo? dir = new DirectoryInfo(normalized);
            while (dir != null && !string.Equals(dir.Name, "bin", StringComparison.OrdinalIgnoreCase))
            {
                dir = dir.Parent;
            }
            if (dir?.Parent != null)
            {
                return dir.Parent.FullName;
            }
        }
        return baseDir;
    }

    public static string GetResourcePath(string relativePath)
    {
        string inBase = Path.Combine(AppContext.BaseDirectory, relativePath);
        if (File.Exists(inBase)) return inBase;

        string inDataDir = Path.Combine(GetBaseDataDirectory(), relativePath);
        if (File.Exists(inDataDir)) return inDataDir;

        string inParent = Path.GetFullPath(Path.Combine(GetBaseDataDirectory(), "..", relativePath));
        if (File.Exists(inParent)) return inParent;

        return inBase;
    }

    public static string ToTitleCasePtBr(string? texto)
    {
        if (string.IsNullOrWhiteSpace(texto))
            return string.Empty;

        var ptBr = new CultureInfo("pt-BR");
        return ptBr.TextInfo.ToTitleCase(texto.Trim().ToLower(ptBr));
    }

    public static void AplicarIcone(Window window)
    {
        foreach (string file in new[] { "logo.ico", "logo.png" })
        {
            try
            {
                string path = GetResourcePath(file);
                if (File.Exists(path))
                {
                    window.Icon = new BitmapImage(new Uri(path, UriKind.Absolute));
                    return;
                }
            }
            catch
            {
                // Tenta o próximo formato
            }
        }
    }

    public static bool ValidarChaveAcessoMod11(string chave)
    {
        if (string.IsNullOrWhiteSpace(chave) || chave.Length != 44)
            return false;

        foreach (char c in chave)
        {
            if (!char.IsDigit(c))
                return false;
        }

        int soma = 0;
        int peso = 2;
        for (int i = 42; i >= 0; i--)
        {
            soma += (chave[i] - '0') * peso;
            peso++;
            if (peso > 9) peso = 2;
        }

        int resto = soma % 11;
        int dvCalculado = (resto == 0 || resto == 1) ? 0 : 11 - resto;
        int dvInformado = chave[43] - '0';

        return dvCalculado == dvInformado;
    }
}
