using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using ConsultaNF.Models;

namespace ConsultaNF.Services;

public class ExcelDatabaseService
{
    public HashSet<string> CarregarChavesRegistradas(string caminhoArquivo)
    {
        var chaves = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (!File.Exists(caminhoArquivo))
            return chaves;

        try
        {
            using var fs = new FileStream(caminhoArquivo, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var wb = new XLWorkbook(fs);
            foreach (var ws in wb.Worksheets)
            {
                int lastRow = ws.LastRowUsed()?.RowNumber() ?? 0;
                for (int r = 2; r <= lastRow; r++)
                {
                    string chave = ws.Cell(r, 6).GetString().Trim();
                    if (!string.IsNullOrEmpty(chave))
                    {
                        chaves.Add(chave);
                    }
                }
            }
        }
        catch
        {
            // Se falhar leitura inicial, retorna conjunto vazio
        }

        return chaves;
    }

    public void InicializarPlanilha(string caminhoArquivo, string abaAtual)
    {
        if (!File.Exists(caminhoArquivo))
        {
            string? dir = Path.GetDirectoryName(caminhoArquivo);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet(abaAtual);
            EscreverCabecalho(ws);
            AjustarColunas(ws);
            wb.SaveAs(caminhoArquivo);
            return;
        }

        using (var wb = new XLWorkbook(caminhoArquivo))
        {
            foreach (var ws in wb.Worksheets)
            {
                if ((ws.LastRowUsed()?.RowNumber() ?? 0) >= 1)
                {
                    int lastCol = ws.LastColumnUsed()?.ColumnNumber() ?? 0;
                    var headerRow = new List<string>();
                    for (int c = 1; c <= lastCol; c++)
                    {
                        headerRow.Add(ws.Cell(1, c).GetString());
                    }

                    if (!headerRow.Contains("VALOR TOTAL") && headerRow.Contains("QTD VOL."))
                    {
                        int idxQtd = headerRow.IndexOf("QTD VOL.") + 1;
                        ws.Column(idxQtd).InsertColumnsAfter(1);
                        ws.Cell(1, idxQtd + 1).Value = "VALOR TOTAL";
                        headerRow.Insert(idxQtd, "VALOR TOTAL");
                    }

                    string[] novasColunas =
                    {
                        "ORDEM DE COMPRA", "ENTREGA NO PRAZO", "TEMPERATURA",
                        "ENTREGA TOTAL", "SETOR DESTINO", "CLASSE PRODUTO"
                    };

                    foreach (string col in novasColunas)
                    {
                        if (!headerRow.Contains(col))
                        {
                            headerRow.Add(col);
                            ws.Cell(1, headerRow.Count).Value = col;
                        }
                    }
                }
            }

            if (!wb.Worksheets.Contains(abaAtual))
            {
                var ws = wb.AddWorksheet(abaAtual);
                EscreverCabecalho(ws);
            }

            foreach (var ws in wb.Worksheets)
            {
                AjustarColunas(ws);
            }

            wb.Save();
        }
    }

    public void SalvarNota(string caminhoArquivo, string abaAtual, NotaFiscalRegistro nota)
    {
        using var wb = File.Exists(caminhoArquivo) ? new XLWorkbook(caminhoArquivo) : new XLWorkbook();

        IXLWorksheet? wsFound;
        if (!wb.Worksheets.TryGetWorksheet(abaAtual, out wsFound) || wsFound == null)
        {
            wsFound = wb.AddWorksheet(abaAtual);
            EscreverCabecalho(wsFound);
        }
        IXLWorksheet ws = wsFound;

        int nextRow = (ws.LastRowUsed()?.RowNumber() ?? 1) + 1;
        EscreverLinhaNota(ws, nextRow, nota);
        AjustarColunas(ws);

        if (File.Exists(caminhoArquivo))
            wb.Save();
        else
            wb.SaveAs(caminhoArquivo);
    }

    public List<NotaFiscalRegistro> BuscarNotas(string caminhoArquivo, string modo, string termo)
    {
        var resultados = new List<NotaFiscalRegistro>();
        if (!File.Exists(caminhoArquivo))
            return resultados;

        string termoLower = termo.ToLowerInvariant();

        using var fs = new FileStream(caminhoArquivo, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var wb = new XLWorkbook(fs);

        foreach (var ws in wb.Worksheets.Reverse())
        {
            int lastRow = ws.LastRowUsed()?.RowNumber() ?? 0;
            for (int r = lastRow; r >= 2; r--)
            {
                var reg = LerRegistroLinha(ws, r);
                string dadoAlvo = modo switch
                {
                    "Data Recebimento" => reg.DataRecebimento,
                    "Colaborador" => reg.Colaborador,
                    "Fornecedor" => reg.Fornecedor,
                    "Data Emissão" => reg.DataEmissao,
                    "Chave de Acesso" => reg.ChaveAcesso,
                    "Ordem de Compra" => reg.OrdemCompra,
                    _ => string.Empty
                };

                if (string.IsNullOrEmpty(termoLower) || dadoAlvo.ToLowerInvariant().Contains(termoLower, StringComparison.Ordinal))
                {
                    resultados.Add(reg);
                }
            }
        }

        return resultados;
    }

    public void EditarNota(string caminhoArquivo, string sheetName, string chaveAlvo, NotaFiscalRegistro atualizada)
    {
        using var wb = new XLWorkbook(caminhoArquivo);
        if (!wb.Worksheets.TryGetWorksheet(sheetName, out var ws))
        {
            throw new Exception($"Aba '{sheetName}' não encontrada no banco de dados.");
        }

        int lastRow = ws.LastRowUsed()?.RowNumber() ?? 0;
        int linhaAlvo = -1;
        for (int r = lastRow; r >= 2; r--)
        {
            if (string.Equals(ws.Cell(r, 6).GetString().Trim(), chaveAlvo.Trim(), StringComparison.Ordinal))
            {
                linhaAlvo = r;
                break;
            }
        }

        if (linhaAlvo == -1)
        {
            throw new Exception("Não foi possível encontrar a linha desta nota na planilha.");
        }

        ws.Cell(linhaAlvo, 3).Value = atualizada.Fornecedor;
        ws.Cell(linhaAlvo, 4).Value = atualizada.NotaFiscal;
        ws.Cell(linhaAlvo, 5).Value = atualizada.DataEmissao;
        ws.Cell(linhaAlvo, 7).Value = atualizada.Especie;
        ws.Cell(linhaAlvo, 8).Value = atualizada.QtdVolumes;
        ws.Cell(linhaAlvo, 9).Value = atualizada.ValorTotal;
        ws.Cell(linhaAlvo, 13).Value = atualizada.OrdemCompra;
        ws.Cell(linhaAlvo, 14).Value = atualizada.EntregaNoPrazo;
        ws.Cell(linhaAlvo, 15).Value = atualizada.Temperatura;
        ws.Cell(linhaAlvo, 16).Value = atualizada.EntregaTotal;
        ws.Cell(linhaAlvo, 17).Value = atualizada.SetorDestino;
        ws.Cell(linhaAlvo, 18).Value = atualizada.ClasseProduto;

        AjustarColunas(ws);
        wb.Save();
    }

    public void AtualizarLinkPdf(string caminhoArquivo, string sheetName, string chaveAlvo, string novoLinkPdf)
    {
        if (!File.Exists(caminhoArquivo)) return;

        using var wb = new XLWorkbook(caminhoArquivo);
        if (!wb.Worksheets.TryGetWorksheet(sheetName, out var ws))
            return;

        int lastRow = ws.LastRowUsed()?.RowNumber() ?? 0;
        for (int r = lastRow; r >= 2; r--)
        {
            if (string.Equals(ws.Cell(r, 6).GetString().Trim(), chaveAlvo.Trim(), StringComparison.Ordinal))
            {
                if (novoLinkPdf.StartsWith("=", StringComparison.Ordinal))
                    ws.Cell(r, 12).FormulaA1 = novoLinkPdf[1..];
                else
                    ws.Cell(r, 12).Value = novoLinkPdf;

                AjustarColunas(ws);
                wb.Save();
                break;
            }
        }
    }

    public (bool Encontrou, string? NumeroNf) ExcluirNota(string caminhoArquivo, string chaveAlvo)
    {
        if (!File.Exists(caminhoArquivo))
            return (false, null);

        using var wb = new XLWorkbook(caminhoArquivo);
        foreach (var ws in wb.Worksheets)
        {
            int lastRow = ws.LastRowUsed()?.RowNumber() ?? 0;
            for (int r = lastRow; r >= 2; r--)
            {
                string chaveCelula = ws.Cell(r, 6).GetString().Trim();
                if (string.Equals(chaveCelula, chaveAlvo.Trim(), StringComparison.Ordinal))
                {
                    string nf = ws.Cell(r, 4).GetString().Trim();
                    ws.Row(r).Delete();
                    AjustarColunas(ws);
                    wb.Save();
                    return (true, nf);
                }
            }
        }

        return (false, null);
    }

    public List<NotaFiscalRegistro> CarregarNotasParaRelatorio(string caminhoArquivo, DateTime dtIni, DateTime dtFim, string colaboradorAlvo)
    {
        var filtradas = new List<NotaFiscalRegistro>();
        if (!File.Exists(caminhoArquivo))
            return filtradas;

        using var fs = new FileStream(caminhoArquivo, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var wb = new XLWorkbook(fs);

        foreach (var ws in wb.Worksheets)
        {
            int lastRow = ws.LastRowUsed()?.RowNumber() ?? 0;
            for (int r = 2; r <= lastRow; r++)
            {
                var reg = LerRegistroLinha(ws, r);
                if (string.IsNullOrWhiteSpace(reg.DataRecebimento))
                    continue;

                if (!TryParseDataExcel(ws.Cell(r, 1), reg.DataRecebimento, out var dtRow))
                    continue;

                if (dtRow.Date >= dtIni.Date && dtRow.Date <= dtFim.Date)
                {
                    string colabTitle = AppPaths.ToTitleCasePtBr(reg.Colaborador);
                    if (colaboradorAlvo == "Todos" ||
                        colabTitle.Contains(colaboradorAlvo, StringComparison.OrdinalIgnoreCase))
                    {
                        filtradas.Add(reg);
                    }
                }
            }
        }

        return filtradas;
    }

    public void ExportarRelatorioExcel(
        string caminhoSalvar,
        string resumoTexto,
        byte[]? graficoPngBytes,
        List<NotaFiscalRegistro> dadosBrutos)
    {
        using var wb = new XLWorkbook();
        var wsResumo = wb.AddWorksheet("Resumo");

        int rowIdx = 1;
        foreach (string linha in resumoTexto.Split('\n'))
        {
            string l = linha.TrimEnd('\r');
            if (!string.IsNullOrWhiteSpace(l))
            {
                wsResumo.Cell(rowIdx++, 1).Value = l;
            }
        }

        if (graficoPngBytes != null && graficoPngBytes.Length > 0)
        {
            using var ms = new MemoryStream(graficoPngBytes);
            int targetRow = Math.Max(5, rowIdx + 1);
            wsResumo.AddPicture(ms).MoveTo(wsResumo.Cell(targetRow, 1));
        }

        var wsBrutos = wb.AddWorksheet("Dados Filtrados");
        EscreverCabecalho(wsBrutos);

        int rBruto = 2;
        foreach (var reg in dadosBrutos)
        {
            EscreverLinhaNota(wsBrutos, rBruto++, reg);
        }

        AjustarColunas(wsBrutos);
        wb.SaveAs(caminhoSalvar);
    }

    private static void EscreverCabecalho(IXLWorksheet ws)
    {
        for (int i = 0; i < AppPaths.CabecalhosExcel.Length; i++)
        {
            ws.Cell(1, i + 1).Value = AppPaths.CabecalhosExcel[i];
        }
    }

    private static void EscreverLinhaNota(IXLWorksheet ws, int row, NotaFiscalRegistro nota)
    {
        ws.Cell(row, 1).Value = nota.DataRecebimento;
        ws.Cell(row, 2).Value = nota.Colaborador;
        ws.Cell(row, 3).Value = nota.Fornecedor;
        ws.Cell(row, 4).Value = nota.NotaFiscal;
        ws.Cell(row, 5).Value = nota.DataEmissao;
        ws.Cell(row, 6).Value = nota.ChaveAcesso;
        ws.Cell(row, 7).Value = nota.Especie;
        ws.Cell(row, 8).Value = nota.QtdVolumes;
        ws.Cell(row, 9).Value = nota.ValorTotal;
        ws.Cell(row, 10).Value = nota.HorarioRecebimento;
        ws.Cell(row, 11).Value = nota.NfProblema;

        if (!string.IsNullOrWhiteSpace(nota.LinkPdf) && nota.LinkPdf.StartsWith("=", StringComparison.Ordinal))
        {
            ws.Cell(row, 12).FormulaA1 = nota.LinkPdf[1..];
        }
        else
        {
            ws.Cell(row, 12).Value = nota.LinkPdf;
        }

        ws.Cell(row, 13).Value = nota.OrdemCompra;
        ws.Cell(row, 14).Value = nota.EntregaNoPrazo;
        ws.Cell(row, 15).Value = nota.Temperatura;
        ws.Cell(row, 16).Value = nota.EntregaTotal;
        ws.Cell(row, 17).Value = nota.SetorDestino;
        ws.Cell(row, 18).Value = nota.ClasseProduto;
    }

    private static NotaFiscalRegistro LerRegistroLinha(IXLWorksheet ws, int row)
    {
        string linkCell = ws.Cell(row, 12).HasFormula
            ? "=" + ws.Cell(row, 12).FormulaA1
            : LerCelulaComoTexto(ws.Cell(row, 12));

        return new NotaFiscalRegistro
        {
            DataRecebimento = LerDataOuTexto(ws.Cell(row, 1)),
            Colaborador = LerCelulaComoTexto(ws.Cell(row, 2)),
            Fornecedor = LerCelulaComoTexto(ws.Cell(row, 3)),
            NotaFiscal = LerCelulaComoTexto(ws.Cell(row, 4)),
            DataEmissao = LerDataOuTexto(ws.Cell(row, 5)),
            ChaveAcesso = LerCelulaComoTexto(ws.Cell(row, 6)),
            Especie = LerCelulaComoTexto(ws.Cell(row, 7)),
            QtdVolumes = LerCelulaComoTexto(ws.Cell(row, 8)),
            ValorTotal = LerCelulaComoTexto(ws.Cell(row, 9)),
            HorarioRecebimento = LerCelulaComoTexto(ws.Cell(row, 10)),
            NfProblema = LerCelulaComoTexto(ws.Cell(row, 11)),
            LinkPdf = linkCell,
            OrdemCompra = LerCelulaComoTexto(ws.Cell(row, 13)),
            EntregaNoPrazo = LerCelulaComoTexto(ws.Cell(row, 14)),
            Temperatura = LerCelulaComoTexto(ws.Cell(row, 15)),
            EntregaTotal = LerCelulaComoTexto(ws.Cell(row, 16)),
            SetorDestino = LerCelulaComoTexto(ws.Cell(row, 17)),
            ClasseProduto = LerCelulaComoTexto(ws.Cell(row, 18)),
            SheetName = ws.Name,
            RowNumber = row
        };
    }

    private static string LerCelulaComoTexto(IXLCell cell)
    {
        if (cell.IsEmpty())
            return string.Empty;
        return cell.GetFormattedString().Trim();
    }

    private static string LerDataOuTexto(IXLCell cell)
    {
        if (cell.IsEmpty())
            return string.Empty;
        if (cell.DataType == XLDataType.DateTime)
        {
            return cell.GetDateTime().ToString("dd/MM/yy");
        }
        return cell.GetFormattedString().Trim();
    }

    private static bool TryParseDataExcel(IXLCell cell, string dataStr, out DateTime dt)
    {
        if (cell.DataType == XLDataType.DateTime)
        {
            dt = cell.GetDateTime();
            return true;
        }

        string[] formats = { "dd/MM/yy", "dd/MM/yyyy", "yyyy-MM-dd" };
        return DateTime.TryParseExact(dataStr.Trim(), formats, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt);
    }

    private static void AjustarColunas(IXLWorksheet ws)
    {
        try
        {
            foreach (var col in ws.ColumnsUsed())
            {
                col.AdjustToContents();
                col.Width = Math.Clamp(col.Width + 3.0, 10.0, 65.0);
            }
        }
        catch
        {
            // Ignora caso falhe cálculo de largura
        }
    }
}
