using System;
using System.Globalization;
using System.Linq;
using System.Xml.Linq;
using ConsultaNF.Models;

namespace ConsultaNF.Services;

public static class XmlParserService
{
    public static XmlNotaData ParseXmlFile(string caminhoXml)
    {
        XDocument doc = XDocument.Load(caminhoXml);
        return ExtractFromDocument(doc, forLocalImport: true);
    }

    public static XmlNotaData ParseXmlString(string xmlContent)
    {
        XDocument doc = XDocument.Parse(xmlContent);
        return ExtractFromDocument(doc, forLocalImport: false);
    }

    private static XmlNotaData ExtractFromDocument(XDocument doc, bool forLocalImport)
    {
        var data = new XmlNotaData
        {
            NumeroNf = forLocalImport ? string.Empty : "S/N",
            Fornecedor = forLocalImport ? string.Empty : "Desconhecido"
        };

        if (doc.Root == null)
            return data;

        bool nfDefinido = false;
        bool fornDefinido = false;

        foreach (var elem in doc.Root.DescendantsAndSelf())
        {
            string tag = elem.Name.LocalName;

            if (tag == "chNFe" && string.IsNullOrEmpty(data.Chave))
            {
                data.Chave = elem.Value.Trim();
            }
            else if (tag == "nNF" && !nfDefinido)
            {
                data.NumeroNf = elem.Value.Trim();
                nfDefinido = true;
            }
            else if (tag == "dhEmi" && string.IsNullOrEmpty(data.DataEmissao))
            {
                string raw = elem.Value.Trim();
                string datePart = raw.Split('T')[0];
                if (DateTime.TryParseExact(datePart, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt))
                {
                    data.DataEmissao = dt.ToString("dd/MM/yy");
                }
                else
                {
                    data.DataEmissao = raw.Length >= 10 ? raw[..10] : raw;
                }
            }
            else if (tag == "emit" && !fornDefinido)
            {
                var xNome = elem.Elements().FirstOrDefault(x => x.Name.LocalName == "xNome");
                if (xNome != null)
                {
                    data.Fornecedor = xNome.Value.Trim();
                    fornDefinido = true;
                }
            }
            else if (tag == "qVol" && string.IsNullOrEmpty(data.QtdVolumes))
            {
                data.QtdVolumes = elem.Value.Trim();
            }
            else if (tag == "vNF" && string.IsNullOrEmpty(data.ValorTotal))
            {
                data.ValorTotal = elem.Value.Trim();
            }
        }

        return data;
    }
}
