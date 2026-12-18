using System;
using System.Globalization;
using System.Windows;
using System.Windows.Media;

namespace ConsultaNF.Models;

public class NotaFiscalRegistro
{
    public string DataRecebimento { get; set; } = string.Empty;
    public string Colaborador { get; set; } = string.Empty;
    public string Fornecedor { get; set; } = string.Empty;
    public string NotaFiscal { get; set; } = string.Empty;
    public string DataEmissao { get; set; } = string.Empty;
    public string ChaveAcesso { get; set; } = string.Empty;
    public string Especie { get; set; } = string.Empty;
    public string QtdVolumes { get; set; } = string.Empty;
    public string ValorTotal { get; set; } = string.Empty;
    public string HorarioRecebimento { get; set; } = string.Empty;
    public string NfProblema { get; set; } = string.Empty;
    public string LinkPdf { get; set; } = string.Empty;
    public string OrdemCompra { get; set; } = string.Empty;
    public string EntregaNoPrazo { get; set; } = string.Empty;
    public string Temperatura { get; set; } = string.Empty;
    public string EntregaTotal { get; set; } = string.Empty;
    public string SetorDestino { get; set; } = string.Empty;
    public string ClasseProduto { get; set; } = string.Empty;

    public string SheetName { get; set; } = string.Empty;
    public int RowNumber { get; set; }

    public string ValorFormatado
    {
        get
        {
            if (string.IsNullOrWhiteSpace(ValorTotal))
                return string.Empty;

            if (TryParseDecimal(ValorTotal, out decimal valor))
            {
                return $"R$ {valor.ToString("N2", new CultureInfo("pt-BR"))}";
            }

            return $"R$ {ValorTotal}";
        }
    }

    public bool TemValor => !string.IsNullOrWhiteSpace(ValorTotal);
    public bool TemOc => !string.IsNullOrWhiteSpace(OrdemCompra);
    public bool TemPrazo => !string.IsNullOrWhiteSpace(EntregaNoPrazo);
    public bool TemTemp => !string.IsNullOrWhiteSpace(Temperatura);
    public bool TemEntregaTotal => !string.IsNullOrWhiteSpace(EntregaTotal);
    public bool TemNaoPadrao => !string.IsNullOrWhiteSpace(SetorDestino) || !string.IsNullOrWhiteSpace(ClasseProduto);

    public string NaoPadraoTexto
    {
        get
        {
            string s = !string.IsNullOrWhiteSpace(SetorDestino) ? $"NP - Setor: {SetorDestino}" : "NP - Setor N/A";
            s += !string.IsNullOrWhiteSpace(ClasseProduto) ? $" | Classe: {ClasseProduto}" : " | Classe N/A";
            return s;
        }
    }

    public bool TemProblema =>
        !string.IsNullOrWhiteSpace(NfProblema) &&
        !string.Equals(NfProblema.Trim(), "NENHUM", StringComparison.OrdinalIgnoreCase);

    public static bool TryParseDecimal(string? raw, out decimal result)
    {
        result = 0m;
        if (string.IsNullOrWhiteSpace(raw))
            return false;

        string cleaned = raw.Replace("R$", "", StringComparison.OrdinalIgnoreCase).Trim();
        if (cleaned.Contains(',') && cleaned.Contains('.'))
        {
            // Se o último separador for vírgula, formato pt-BR (1.234,56)
            if (cleaned.LastIndexOf(',') > cleaned.LastIndexOf('.'))
                cleaned = cleaned.Replace(".", "").Replace(",", ".");
            else
                cleaned = cleaned.Replace(",", "");
        }
        else if (cleaned.Contains(','))
        {
            cleaned = cleaned.Replace(",", ".");
        }

        return decimal.TryParse(cleaned, NumberStyles.Any, CultureInfo.InvariantCulture, out result);
    }

    public static string NormalizeDecimalForStorage(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw))
            return string.Empty;

        string cleaned = raw.Replace("R$", "", StringComparison.OrdinalIgnoreCase).Trim();
        if (cleaned.Contains(',') && cleaned.Contains('.'))
        {
            if (cleaned.LastIndexOf(',') > cleaned.LastIndexOf('.'))
                return cleaned.Replace(".", "").Replace(",", ".");
            return cleaned.Replace(",", "");
        }
        if (cleaned.Contains(','))
        {
            return cleaned.Replace(",", ".");
        }
        return cleaned;
    }

    public object[] ToRowArray() => new object[]
    {
        DataRecebimento,
        Colaborador,
        Fornecedor,
        NotaFiscal,
        DataEmissao,
        ChaveAcesso,
        Especie,
        QtdVolumes,
        ValorTotal,
        HorarioRecebimento,
        NfProblema,
        LinkPdf,
        OrdemCompra,
        EntregaNoPrazo,
        Temperatura,
        EntregaTotal,
        SetorDestino,
        ClasseProduto
    };
}
