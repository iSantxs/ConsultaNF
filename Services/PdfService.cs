using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using ConsultaNF.Models;
using UglyToad.PdfPig;

namespace ConsultaNF.Services;

public static class PdfService
{
    public static PdfExtractResult ProcessarPdf(string caminhoPdf)
    {
        var resultado = new PdfExtractResult();

        try
        {
            byte[] pdfBytes = File.ReadAllBytes(caminhoPdf);
            resultado.PdfBase64 = Convert.ToBase64String(pdfBytes);

            var sbTexto = new StringBuilder();
            try
            {
                using var document = PdfDocument.Open(pdfBytes);
                foreach (var page in document.GetPages())
                {
                    string pageText = ExtrairTextoOrdenadoPorLinhas(page);
                    if (!string.IsNullOrWhiteSpace(pageText))
                    {
                        sbTexto.AppendLine(pageText);
                    }
                }
            }
            catch
            {
                // Continua mesmo se extração de texto falhar em PDF escaneado
            }

            string textoPdf = sbTexto.ToString();
            resultado.TextoPdf = textoPdf;

            // 1. Chave de Acesso (44 dígitos com possíveis espaços/pontos/traços)
            var chaveMatch = Regex.Match(textoPdf, @"\b(?:\d[\s\.\-]*){44}\b");
            if (chaveMatch.Success)
            {
                string chave = Regex.Replace(chaveMatch.Value, @"[\s\.\-]", "");
                resultado.Chave = chave;
                if (chave.Length >= 34 && long.TryParse(chave.Substring(25, 9), out long nfNum))
                {
                    resultado.NumeroNf = nfNum.ToString();
                }
            }

            // 2. Número da NF (fallback)
            if (string.IsNullOrEmpty(resultado.NumeroNf))
            {
                var nfMatch = Regex.Match(textoPdf, @"N[\s]*[º°\.]?[\s]*([0-9\.]+)", RegexOptions.IgnoreCase);
                if (nfMatch.Success)
                {
                    string cleanNf = nfMatch.Groups[1].Value.Replace(".", "");
                    if (long.TryParse(cleanNf, out long nfNum))
                    {
                        resultado.NumeroNf = nfNum.ToString();
                    }
                }
            }

            // 3. Data de Emissão
            var dataMatch = Regex.Match(textoPdf, @"DATA DA EMISSÃO\s*\n\s*(\d{2}/\d{2}/\d{4})", RegexOptions.IgnoreCase);
            if (dataMatch.Success)
            {
                if (DateTime.TryParseExact(dataMatch.Groups[1].Value, "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt))
                {
                    resultado.DataEmissao = dt.ToString("dd/MM/yy");
                }
            }
            else
            {
                var anyDateMatch = Regex.Match(textoPdf, @"(\d{2}/\d{2}/\d{4})");
                if (anyDateMatch.Success && DateTime.TryParseExact(anyDateMatch.Groups[1].Value, "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt))
                {
                    resultado.DataEmissao = dt.ToString("dd/MM/yy");
                }
            }

            // 4. Valor Total
            var valorMatch = Regex.Match(textoPdf, @"VALOR TOTAL(?: DA NOTA)?[\s\S]{0,80}?R?\$?[\s]*([0-9\.]+,\d{2})", RegexOptions.IgnoreCase);
            if (valorMatch.Success)
            {
                resultado.ValorTotal = valorMatch.Groups[1].Value.Trim();
            }
            if (string.IsNullOrEmpty(resultado.ValorTotal))
            {
                valorMatch = Regex.Match(textoPdf, @"V\.? TOTAL[\s\S]{0,80}?R?\$?[\s]*([0-9\.]+,\d{2})", RegexOptions.IgnoreCase);
                if (valorMatch.Success)
                {
                    resultado.ValorTotal = valorMatch.Groups[1].Value.Trim();
                }
            }

            // 5. Fornecedor
            var fornMatch = Regex.Match(textoPdf, @"(?:NOME\s*/\s*RAZÃO\s*SOCIAL|IDENTIFICAÇÃO\s*DO\s*EMITENTE|EMITENTE)\s*\n\s*([A-Z0-9\-\.\s&]{5,60})\b", RegexOptions.IgnoreCase);
            if (fornMatch.Success)
            {
                resultado.Fornecedor = fornMatch.Groups[1].Value.Trim();
            }

            if (string.IsNullOrEmpty(resultado.Fornecedor))
            {
                var linhas = textoPdf
                    .Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
                    .Select(l => l.Trim())
                    .Where(l => !string.IsNullOrEmpty(l))
                    .Take(6);

                foreach (var linha in linhas)
                {
                    bool allUpper = linha.Any(char.IsLetter) && linha == linha.ToUpper(new CultureInfo("pt-BR"));
                    if (allUpper && linha.Length > 5 &&
                        !linha.Contains("DANFE", StringComparison.OrdinalIgnoreCase) &&
                        !linha.Contains("DOCUMENTO", StringComparison.OrdinalIgnoreCase) &&
                        !linha.Contains("NOTA FISCAL", StringComparison.OrdinalIgnoreCase))
                    {
                        resultado.Fornecedor = linha;
                        break;
                    }
                }
            }

            return resultado;
        }
        catch (Exception ex)
        {
            throw new Exception($"Falha ao ler o PDF localmente: {ex.Message}", ex);
        }
    }

    private static string ExtrairTextoOrdenadoPorLinhas(UglyToad.PdfPig.Content.Page page)
    {
        var words = page.GetWords().ToList();
        if (words.Count == 0)
            return page.Text ?? string.Empty;

        var linhas = new List<List<UglyToad.PdfPig.Content.Word>>();
        var ordenadas = words.OrderByDescending(w => w.BoundingBox.Bottom).ThenBy(w => w.BoundingBox.Left);

        foreach (var word in ordenadas)
        {
            var linhaCompativel = linhas.FirstOrDefault(l =>
                Math.Abs(l[0].BoundingBox.Bottom - word.BoundingBox.Bottom) <= 4.0);

            if (linhaCompativel != null)
            {
                linhaCompativel.Add(word);
            }
            else
            {
                linhas.Add(new List<UglyToad.PdfPig.Content.Word> { word });
            }
        }

        var sb = new StringBuilder();
        foreach (var linha in linhas.OrderByDescending(l => l[0].BoundingBox.Bottom))
        {
            sb.AppendLine(string.Join(" ", linha.OrderBy(w => w.BoundingBox.Left).Select(w => w.Text)));
        }

        return sb.ToString();
    }
}
