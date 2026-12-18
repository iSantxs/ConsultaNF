namespace ConsultaNF.Models;

public class XmlNotaData
{
    public string Chave { get; set; } = string.Empty;
    public string NumeroNf { get; set; } = "S/N";
    public string Fornecedor { get; set; } = "Desconhecido";
    public string DataEmissao { get; set; } = string.Empty;
    public string QtdVolumes { get; set; } = string.Empty;
    public string ValorTotal { get; set; } = string.Empty;
}

public class PdfExtractResult
{
    public string? PdfBase64 { get; set; }
    public string TextoPdf { get; set; } = string.Empty;
    public string Chave { get; set; } = string.Empty;
    public string NumeroNf { get; set; } = string.Empty;
    public string Fornecedor { get; set; } = string.Empty;
    public string DataEmissao { get; set; } = string.Empty;
    public string ValorTotal { get; set; } = string.Empty;
}

public class ChartBarItem
{
    public string Label { get; set; } = string.Empty;
    public double Value { get; set; }
    public string FormattedValue { get; set; } = string.Empty;
}
