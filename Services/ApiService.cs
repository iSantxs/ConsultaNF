using System;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Json;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;

namespace ConsultaNF.Services;

public class ApiService
{
    private static readonly HttpClient Http = new()
    {
        Timeout = TimeSpan.FromSeconds(12)
    };

    public async Task<(string XmlString, string? PdfBase64)> ConsultarApiGratuitaAsync(string chave)
    {
        using var resp = await Http.PostAsJsonAsync(
            "https://consultadanfe.com/api/v1/consulta",
            new { chave });

        string body = await resp.Content.ReadAsStringAsync();

        if (resp.StatusCode == HttpStatusCode.OK)
        {
            using var doc = JsonDocument.Parse(body);
            var root = doc.RootElement;

            string? xmlB64 = root.TryGetProperty("xml_base64", out var xProp) ? xProp.GetString() : null;
            string? pdfB64 = root.TryGetProperty("pdf_base64", out var pProp) ? pProp.GetString() : null;

            if (string.IsNullOrWhiteSpace(xmlB64))
            {
                throw new Exception("A SEFAZ não retornou o XML desta nota.");
            }

            string xmlString = Encoding.UTF8.GetString(Convert.FromBase64String(xmlB64));
            return (xmlString, pdfB64);
        }

        string erroMsg = $"A API Gratuita retornou erro. Status: {(int)resp.StatusCode}";
        try
        {
            using var errDoc = JsonDocument.Parse(body);
            foreach (string key in new[] { "error", "message", "msg", "detalhes" })
            {
                if (errDoc.RootElement.TryGetProperty(key, out var valProp))
                {
                    string? msg = valProp.GetString();
                    if (!string.IsNullOrWhiteSpace(msg))
                    {
                        erroMsg = $"API Gratuita ({(int)resp.StatusCode}): {msg}";
                        break;
                    }
                }
            }
        }
        catch
        {
            // Ignora JSON inválido
        }

        throw new Exception(erroMsg);
    }

    public async Task<(string XmlString, string? PdfBase64)> ConsultarApiPagaAsync(string chave, string apiKey)
    {
        // 1. Adicionar nota na área do cliente MeuDanfe
        using (var reqAdd = new HttpRequestMessage(HttpMethod.Put, $"https://api.meudanfe.com.br/v2/fd/add/{chave}"))
        {
            reqAdd.Headers.Add("api-key", apiKey);
            using var respAdd = await Http.SendAsync(reqAdd);

            if (respAdd.StatusCode != HttpStatusCode.OK)
            {
                if (respAdd.StatusCode is HttpStatusCode.PaymentRequired or HttpStatusCode.Forbidden)
                {
                    throw new Exception("Saldo insuficiente no MeuDanfe ou Chave Inválida.");
                }
                throw new Exception($"A API MeuDanfe retornou erro no ADD. Status: {(int)respAdd.StatusCode}");
            }
        }

        // 2. Buscar XML
        string xmlString;
        using (var reqXml = new HttpRequestMessage(HttpMethod.Get, $"https://api.meudanfe.com.br/v2/fd/get/xml/{chave}"))
        {
            reqXml.Headers.Add("api-key", apiKey);
            using var respXml = await Http.SendAsync(reqXml);

            if (respXml.StatusCode != HttpStatusCode.OK)
            {
                throw new Exception($"Falha ao buscar XML no MeuDanfe. Status: {(int)respXml.StatusCode}");
            }

            string xmlJsonText = await respXml.Content.ReadAsStringAsync();
            using var xmlDoc = JsonDocument.Parse(xmlJsonText);
            xmlString = xmlDoc.RootElement.TryGetProperty("data", out var dataProp)
                ? (dataProp.GetString() ?? string.Empty)
                : string.Empty;
        }

        if (string.IsNullOrWhiteSpace(xmlString) || !xmlString.Contains('<'))
        {
            throw new Exception("A API MeuDanfe não retornou o XML válido.");
        }

        string xmlB64 = Convert.ToBase64String(Encoding.UTF8.GetBytes(xmlString));
        string? pdfB64 = null;

        // 3. Buscar PDF nativo do MeuDanfe
        try
        {
            using var reqPdf = new HttpRequestMessage(HttpMethod.Get, $"https://api.meudanfe.com.br/v2/fd/get/da/{chave}");
            reqPdf.Headers.Add("api-key", apiKey);
            using var respPdf = await Http.SendAsync(reqPdf);

            if (respPdf.StatusCode == HttpStatusCode.OK)
            {
                string pdfJsonText = await respPdf.Content.ReadAsStringAsync();
                using var pdfDoc = JsonDocument.Parse(pdfJsonText);
                if (pdfDoc.RootElement.TryGetProperty("data", out var pdfDataProp))
                {
                    string? data = pdfDataProp.GetString();
                    if (!string.IsNullOrWhiteSpace(data))
                    {
                        pdfB64 = data;
                    }
                }
            }
        }
        catch
        {
            // Tenta fallback abaixo
        }

        // Fallback: converter XML para PDF pela API gratuita
        if (string.IsNullOrWhiteSpace(pdfB64))
        {
            try
            {
                using var respFb = await Http.PostAsJsonAsync(
                    "https://consultadanfe.com/api/v1/danfe",
                    new { xml_base64 = xmlB64 });

                if (respFb.StatusCode == HttpStatusCode.OK)
                {
                    string fbText = await respFb.Content.ReadAsStringAsync();
                    using var fbDoc = JsonDocument.Parse(fbText);
                    if (fbDoc.RootElement.TryGetProperty("pdf_base64", out var fbProp))
                    {
                        pdfB64 = fbProp.GetString();
                    }
                }
            }
            catch
            {
                // Falha na conversão não impede o salvamento do XML
            }
        }

        return (xmlString, pdfB64);
    }

    public async Task<string?> ConverterXmlParaPdfAsync(string caminhoXml)
    {
        try
        {
            byte[] fileBytes = await File.ReadAllBytesAsync(caminhoXml);
            using var content = new MultipartFormDataContent();
            using var fileContent = new ByteArrayContent(fileBytes);
            content.Add(fileContent, "xml", Path.GetFileName(caminhoXml));

            using var resp = await Http.PostAsync("https://consultadanfe.com/api/v1/danfe", content);
            if (resp.StatusCode == HttpStatusCode.OK)
            {
                string json = await resp.Content.ReadAsStringAsync();
                using var doc = JsonDocument.Parse(json);
                if (doc.RootElement.TryGetProperty("pdf_base64", out var prop))
                {
                    return prop.GetString();
                }
            }
        }
        catch
        {
            // Silencioso igual ao Python
        }
        return null;
    }

    public async Task<string?> ConverterXmlStringParaPdfAsync(string xmlString)
    {
        try
        {
            string xmlB64 = Convert.ToBase64String(Encoding.UTF8.GetBytes(xmlString));
            using var resp = await Http.PostAsJsonAsync(
                "https://consultadanfe.com/api/v1/danfe",
                new { xml_base64 = xmlB64 });

            if (resp.StatusCode == HttpStatusCode.OK)
            {
                string fbText = await resp.Content.ReadAsStringAsync();
                using var fbDoc = JsonDocument.Parse(fbText);
                if (fbDoc.RootElement.TryGetProperty("pdf_base64", out var fbProp))
                {
                    return fbProp.GetString();
                }
            }
        }
        catch
        {
            // Silencioso
        }
        return null;
    }

    public async Task<byte[]?> BaixarBytesAsync(string url)
    {
        try
        {
            using var cts = new System.Threading.CancellationTokenSource(TimeSpan.FromSeconds(3));
            return await Http.GetByteArrayAsync(url, cts.Token);
        }
        catch
        {
            return null;
        }
    }
}
