// Firma: FRANCO LARA - 05/12/2026 | Firma XMLDSig del UBL con el certificado digital, empaquetado ZIP, cliente SOAP de SUNAT (sendBill, sendSummary, getStatus) y lectura del CDR.
using System.IO.Compression;
using System.Net.Http.Headers;
using System.Security.Cryptography.X509Certificates;
using System.Security.Cryptography.Xml;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace AdmFralsetech.Infrastructure.Sunat;

/// <summary>Configuración de facturación electrónica. Las claves se leen de user-secrets o variables de entorno, nunca del repositorio.</summary>
public sealed class SunatOptions
{
    /// <summary>Ruta del certificado .pfx/.p12 (en beta puede ser autofirmado).</summary>
    public string? CertificatePath { get; set; }
    public string? CertificatePassword { get; set; }
    /// <summary>Usuario SOL secundario sin el RUC (por ejemplo, FACTURA01). En beta, si se omite, se usa MODDATOS.</summary>
    public string? SolUser { get; set; }
    public string? SolPassword { get; set; }
    /// <summary>SHA256 (por defecto) o SHA1 para el método de firma.</summary>
    public string SignatureAlgorithm { get; set; } = "SHA256";
    public string BetaUrl { get; set; } = "https://e-beta.sunat.gob.pe/ol-ti-itcpfegem-beta/billService";
    public string ProductionUrl { get; set; } = "https://e-factura.sunat.gob.pe/ol-ti-itcpfegem/billService";
    public int TimeoutSeconds { get; set; } = 60;
}

public static class XmlSigner
{
    /// <summary>Firma el documento (firma envuelta en ext:ExtensionContent) y devuelve el XML firmado y el DigestValue (hash del comprobante).</summary>
    public static (string Xml, string Digest) Sign(XDocument document, X509Certificate2 certificate, string algorithm)
    {
        var xml = new XmlDocument { PreserveWhitespace = true };
        using (var reader = document.CreateReader()) xml.Load(reader);
        if (xml.FirstChild is XmlDeclaration declaration) declaration.Encoding = "UTF-8";
        else xml.InsertBefore(xml.CreateXmlDeclaration("1.0", "UTF-8", "no"), xml.DocumentElement);
        var sha1 = string.Equals(algorithm, "SHA1", StringComparison.OrdinalIgnoreCase);
        var signed = new SignedXml(xml) { SigningKey = certificate.GetRSAPrivateKey() ?? throw new InvalidOperationException("El certificado no tiene una clave privada RSA.") };
        signed.SignedInfo!.SignatureMethod = sha1 ? SignedXml.XmlDsigRSASHA1Url : SignedXml.XmlDsigRSASHA256Url;
        signed.SignedInfo.CanonicalizationMethod = SignedXml.XmlDsigC14NTransformUrl;
        var reference = new Reference("") { DigestMethod = sha1 ? SignedXml.XmlDsigSHA1Url : SignedXml.XmlDsigSHA256Url };
        reference.AddTransform(new XmlDsigEnvelopedSignatureTransform());
        signed.AddReference(reference);
        var keyInfo = new KeyInfo();
        keyInfo.AddClause(new KeyInfoX509Data(certificate));
        signed.KeyInfo = keyInfo;
        signed.Signature.Id = UblBuilder.SignatureId;
        signed.ComputeSignature();
        var signature = signed.GetXml();
        var manager = new XmlNamespaceManager(xml.NameTable);
        manager.AddNamespace("ext", "urn:oasis:names:specification:ubl:schema:xsd:CommonExtensionComponents-2");
        var content = xml.SelectSingleNode("//ext:UBLExtensions/ext:UBLExtension[last()]/ext:ExtensionContent", manager)
            ?? throw new InvalidOperationException("El XML no tiene ext:ExtensionContent para la firma.");
        content.AppendChild(xml.ImportNode(signature, true));
        var digest = signature.GetElementsByTagName("DigestValue")[0]?.InnerText ?? "";
        return (xml.OuterXml, digest);
    }

    public static X509Certificate2 Load(string path, string? password)
        => X509CertificateLoader.LoadPkcs12FromFile(path, password, X509KeyStorageFlags.EphemeralKeySet);
}

public static class SunatZip
{
    public static byte[] Pack(string name, string xml)
    {
        using var memory = new MemoryStream();
        using (var zip = new ZipArchive(memory, ZipArchiveMode.Create, true))
        {
            var entry = zip.CreateEntry(name + ".xml", CompressionLevel.Optimal);
            using var stream = entry.Open();
            var bytes = new UTF8Encoding(false).GetBytes(xml);
            stream.Write(bytes);
        }
        return memory.ToArray();
    }

    /// <summary>Lee el CDR (R-*.xml dentro del ZIP): código de respuesta, descripción y observaciones.</summary>
    public static (string Code, string Description, IReadOnlyList<string> Notes) ReadCdr(byte[] zipBytes)
    {
        using var memory = new MemoryStream(zipBytes);
        using var zip = new ZipArchive(memory, ZipArchiveMode.Read);
        var entry = zip.Entries.FirstOrDefault(item => item.Name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
            ?? throw new InvalidDataException("El CDR no contiene un XML.");
        using var stream = entry.Open();
        var document = XDocument.Load(stream);
        XNamespace cbc = "urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2";
        var response = document.Descendants().FirstOrDefault(item => item.Name.LocalName == "Response");
        var code = response?.Element(cbc + "ResponseCode")?.Value ?? document.Descendants(cbc + "ResponseCode").FirstOrDefault()?.Value ?? "";
        var description = response?.Element(cbc + "Description")?.Value ?? document.Descendants(cbc + "Description").FirstOrDefault()?.Value ?? "";
        var notes = document.Root?.Elements(cbc + "Note").Select(item => item.Value).ToList() ?? [];
        return (code.Trim(), description.Trim(), notes);
    }
}

public sealed record SoapReply(bool Ok, string? Code, string? Message, byte[]? Content, string? Ticket, string? StatusCode);

/// <summary>Cliente SOAP del servicio billService de SUNAT con WS-Security (usuario SOL).</summary>
public sealed class SunatSoapClient(HttpClient http)
{
    private const string Service = "http://service.sunat.gob.pe";

    private static string Envelope(string user, string password, string body) =>
        "<soapenv:Envelope xmlns:soapenv=\"http://schemas.xmlsoap.org/soap/envelope/\" xmlns:ser=\"" + Service + "\" " +
        "xmlns:wsse=\"http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd\">" +
        "<soapenv:Header><wsse:Security><wsse:UsernameToken><wsse:Username>" + SecurityElementEscape(user) + "</wsse:Username>" +
        "<wsse:Password>" + SecurityElementEscape(password) + "</wsse:Password></wsse:UsernameToken></wsse:Security></soapenv:Header>" +
        "<soapenv:Body>" + body + "</soapenv:Body></soapenv:Envelope>";

    private static string SecurityElementEscape(string text) => System.Security.SecurityElement.Escape(text) ?? "";

    private async Task<XDocument?> PostAsync(string url, string action, string envelope, CancellationToken ct)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, url) { Content = new StringContent(envelope, Encoding.UTF8, "text/xml") };
        request.Headers.Add("SOAPAction", "urn:" + action);
        request.Content.Headers.ContentType = new MediaTypeHeaderValue("text/xml") { CharSet = "utf-8" };
        using var response = await http.SendAsync(request, ct);
        var text = await response.Content.ReadAsStringAsync(ct);
        if (string.IsNullOrWhiteSpace(text)) throw new HttpRequestException($"SUNAT respondió {(int)response.StatusCode} sin contenido.");
        try { return XDocument.Parse(text); }
        catch (XmlException) { throw new HttpRequestException($"SUNAT respondió {(int)response.StatusCode} con un contenido no reconocido."); }
    }

    private static SoapReply? Fault(XDocument document)
    {
        var fault = document.Descendants().FirstOrDefault(item => item.Name.LocalName == "Fault");
        if (fault is null) return null;
        var faultCode = fault.Elements().FirstOrDefault(item => item.Name.LocalName == "faultcode")?.Value ?? "";
        var faultString = fault.Elements().FirstOrDefault(item => item.Name.LocalName == "faultstring")?.Value ?? "Error SOAP";
        var digits = new string(faultCode.Where(char.IsDigit).ToArray());
        if (digits.Length == 0 && faultString.All(char.IsDigit)) digits = faultString;
        var message = fault.Descendants().FirstOrDefault(item => item.Name.LocalName == "message")?.Value;
        return new SoapReply(false, digits.Length == 0 ? null : digits.TrimStart('0').PadLeft(1, '0'), message ?? faultString, null, null, null);
    }

    private static string? Value(XDocument document, string name) => document.Descendants().FirstOrDefault(item => item.Name.LocalName == name)?.Value;

    public async Task<SoapReply> SendBillAsync(string url, string user, string password, string zipName, byte[] zip, CancellationToken ct)
    {
        var body = $"<ser:sendBill><fileName>{zipName}</fileName><contentFile>{Convert.ToBase64String(zip)}</contentFile></ser:sendBill>";
        var document = await PostAsync(url, "sendBill", Envelope(user, password, body), ct);
        if (document is null) return new(false, null, "Sin respuesta", null, null, null);
        if (Fault(document) is { } fault) return fault;
        var content = Value(document, "applicationResponse");
        return content is null ? new(false, null, "SUNAT no devolvió el CDR.", null, null, null) : new(true, null, null, Convert.FromBase64String(content), null, null);
    }

    public async Task<SoapReply> SendSummaryAsync(string url, string user, string password, string zipName, byte[] zip, CancellationToken ct)
    {
        var body = $"<ser:sendSummary><fileName>{zipName}</fileName><contentFile>{Convert.ToBase64String(zip)}</contentFile></ser:sendSummary>";
        var document = await PostAsync(url, "sendSummary", Envelope(user, password, body), ct);
        if (document is null) return new(false, null, "Sin respuesta", null, null, null);
        if (Fault(document) is { } fault) return fault;
        var ticket = Value(document, "ticket");
        return ticket is null ? new(false, null, "SUNAT no devolvió el ticket.", null, null, null) : new(true, null, null, null, ticket, null);
    }

    public async Task<SoapReply> GetStatusAsync(string url, string user, string password, string ticket, CancellationToken ct)
    {
        var body = $"<ser:getStatus><ticket>{SecurityElementEscape(ticket)}</ticket></ser:getStatus>";
        var document = await PostAsync(url, "getStatus", Envelope(user, password, body), ct);
        if (document is null) return new(false, null, "Sin respuesta", null, null, null);
        if (Fault(document) is { } fault) return fault;
        var status = Value(document, "statusCode");
        var content = Value(document, "content");
        return new(true, null, null, string.IsNullOrWhiteSpace(content) ? null : Convert.FromBase64String(content), ticket, status);
    }
}
