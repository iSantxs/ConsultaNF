using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Encodings.Web;
using System.Text.Json;
using ConsultaNF.Models;

namespace ConsultaNF.Services;

public class ConfigService
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        WriteIndented = true,
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
    };

    public static readonly List<string> UsuariosPadraoDefault = new()
    {
        "Ithalo Dias",
        "Nathan Barbosa",
        "Alex Junior"
    };

    public static readonly List<string> EspeciesPadraoDefault = new()
    {
        "1 - Medicamento", "2 - Material Hospitalar", "3 - Ortese e Protese",
        "5 - Copa e Cozinha", "6 - Generos Alimenticios", "7 - Material de Informatica",
        "8 - Material de Obra", "9 - Material de Segurança", "10 - Material de Limpeza",
        "12 - Material de Expediente", "14 - Laboratório", "23 - Chaves/ Carimbos",
        "41 - Material Grafico", "42 - Moveis e Utensilios", "43 - Equipamento de Informatica",
        "44 - Equipamento de Comunicação", "45 - Programa de Informatica",
        "48 - Benfeitoria de Moveis de Terceiros", "51 - Instrumentais", "55 - Material Eletrico",
        "56 - Material Hidraulico", "57 - Material Acabamento", "58 - Material Infra Estrutura",
        "59 - Material de Pintura", "60 - Material Refrigeração", "61 - Material Civil",
        "62 - Material Vidraçaria", "63 - Material Serralheria", "64 - Material Carpintaria",
        "65 - Material Marcenaria"
    };

    public string ConfigFilePath { get; }

    public ConfigService()
    {
        ConfigFilePath = Path.Combine(AppPaths.GetBaseDataDirectory(), "config_sistema.json");
    }

    public AppConfig Carregar()
    {
        AppConfig config = new();

        if (File.Exists(ConfigFilePath))
        {
            try
            {
                string json = File.ReadAllText(ConfigFilePath);
                var loaded = JsonSerializer.Deserialize<AppConfig>(json);
                if (loaded != null)
                {
                    config = loaded;
                }
            }
            catch
            {
                // Mantém defaults caso JSON esteja corrompido
            }
        }

        if (config.Usuarios == null || config.Usuarios.Count == 0)
        {
            config.Usuarios = new List<string>(UsuariosPadraoDefault);
        }

        if (config.Especies == null || config.Especies.Count == 0)
        {
            config.Especies = new List<string>(EspeciesPadraoDefault);
        }

        if (string.IsNullOrWhiteSpace(config.PastaPdfs))
        {
            config.PastaPdfs = Path.Combine(AppPaths.GetBaseDataDirectory(), "PDFs_Recebimento");
        }

        return config;
    }

    public void Salvar(AppConfig config)
    {
        try
        {
            string? dir = Path.GetDirectoryName(ConfigFilePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            string json = JsonSerializer.Serialize(config, JsonOptions);
            File.WriteAllText(ConfigFilePath, json);
        }
        catch
        {
            // Ignora falha silenciosa de escrita igual ao comportamento original
        }
    }
}
