using System.Collections.Generic;
using System.Text.Json.Serialization;

namespace ConsultaNF.Models;

public class AppConfig
{
    [JsonPropertyName("ultimo_usuario")]
    public string UltimoUsuario { get; set; } = string.Empty;

    [JsonPropertyName("excel_path")]
    public string ExcelPath { get; set; } = string.Empty;

    [JsonPropertyName("pasta_pdfs")]
    public string PastaPdfs { get; set; } = string.Empty;

    [JsonPropertyName("usuarios")]
    public List<string> Usuarios { get; set; } = new();

    [JsonPropertyName("especies")]
    public List<string> Especies { get; set; } = new();

    [JsonPropertyName("api_key_meudanfe")]
    public string ApiKeyMeuDanfe { get; set; } = string.Empty;
}
