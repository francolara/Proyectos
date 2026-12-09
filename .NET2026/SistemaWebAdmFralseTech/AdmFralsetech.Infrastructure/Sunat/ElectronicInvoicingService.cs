// Firma: FRANCO LARA - 05/12/2026 | Servicio de facturación electrónica: firma el UBL, envía facturas y notas (sendBill), resúmenes y bajas (sendSummary), consulta tickets y registra cada respuesta.
using AdmFralsetech.Application.Commercial;

namespace AdmFralsetech.Infrastructure.Sunat;

public sealed class ElectronicInvoicingService(IInvoiceRepository invoices, ISunatRepository sunat, ICommercialParametersRepository parameters,
    SunatSoapClient client, SunatOptions options, TimeProvider clock, Microsoft.Extensions.Logging.ILogger<ElectronicInvoicingService> logger) : IElectronicInvoicing
{
    public bool Configured => !string.IsNullOrWhiteSpace(options.CertificatePath) && File.Exists(options.CertificatePath);
    public string Environment { get; private set; } = "BETA";

    private TimeOnly LimaTime => TimeOnly.FromDateTime(TimeZoneInfo.ConvertTime(clock.GetUtcNow(), TimeZoneInfo.FindSystemTimeZoneById("America/Lima")).DateTime);

    private (string Url, string User, string Password) Endpoint(CommercialParameters company)
    {
        Environment = company.AmbienteSunat;
        if (company.AmbienteSunat == "PRODUCCION")
        {
            if (string.IsNullOrWhiteSpace(options.SolUser) || string.IsNullOrWhiteSpace(options.SolPassword))
                throw new CommercialException("Configura el usuario SOL secundario y su clave (Sunat:SolUser y Sunat:SolPassword) para enviar en producción.");
            return (options.ProductionUrl, company.Ruc + options.SolUser, options.SolPassword);
        }
        return (options.BetaUrl, company.Ruc + (string.IsNullOrWhiteSpace(options.SolUser) ? "MODDATOS" : options.SolUser),
            string.IsNullOrWhiteSpace(options.SolPassword) ? "moddatos" : options.SolPassword);
    }

    private System.Security.Cryptography.X509Certificates.X509Certificate2 Certificate()
    {
        if (!Configured) throw new CommercialException("Configura el certificado digital (Sunat:CertificatePath y Sunat:CertificatePassword) para firmar.");
        try { return XmlSigner.Load(options.CertificatePath!, options.CertificatePassword); }
        catch (System.Security.Cryptography.CryptographicException error) { Microsoft.Extensions.Logging.LoggerExtensions.LogWarning(logger, error, "No se pudo abrir el certificado {Path}", options.CertificatePath); throw new CommercialException("No se pudo abrir el certificado digital. Revisa la ruta y la clave."); }
    }

    public async Task<string> SignInvoiceAsync(string actor, long invoiceId, CancellationToken ct)
    {
        var invoice = await invoices.GetAsync(actor, invoiceId, ct) ?? throw new CommercialException("El comprobante no existe.");
        if (invoice.Estado != "EMITIDO" || invoice.Numero is null) throw new CommercialException("Solo se firma un comprobante emitido.");
        if (invoice.EstadoSunat is not (null or "PENDIENTE" or "ERROR")) throw new CommercialException("El comprobante ya fue enviado a SUNAT.");
        var company = await parameters.GetAsync(actor, invoice.FechaEmision, ct);
        var document = invoice.TipoComprobante == "07" ? UblBuilder.CreditNote(invoice, company, LimaTime) : UblBuilder.Invoice(invoice, company, LimaTime);
        using var certificate = Certificate();
        var (xml, digest) = XmlSigner.Sign(document, certificate, options.SignatureAlgorithm);
        await invoices.SaveXmlAsync(actor, invoiceId, digest, xml, ct);
        return $"XML UBL 2.1 firmado. Resumen (hash): {digest}";
    }

    public async Task<string> SendInvoiceAsync(string actor, long invoiceId, CancellationToken ct)
    {
        var invoice = await invoices.GetAsync(actor, invoiceId, ct) ?? throw new CommercialException("El comprobante no existe.");
        if (invoice.ViaResumen) throw new CommercialException("Las boletas y sus notas se informan con el resumen diario.");
        if (invoice.Estado != "EMITIDO" || invoice.EstadoSunat is not (null or "PENDIENTE" or "ERROR")) throw new CommercialException("El comprobante no está pendiente de envío.");
        if (!invoice.TieneXml) { await SignInvoiceAsync(actor, invoiceId, ct); }
        var files = await invoices.FilesAsync(actor, invoiceId, null, ct) ?? throw new CommercialException("No se encontró el XML firmado.");
        var company = await parameters.GetAsync(actor, invoice.FechaEmision, ct);
        var (url, user, password) = Endpoint(company);
        SunatResult result;
        try
        {
            var reply = await client.SendBillAsync(url, user, password, files.NombreArchivo + ".zip", SunatZip.Pack(files.NombreArchivo, files.Xml!), ct);
            if (reply.Ok && reply.Content is { } cdr)
            {
                var (code, description, notes) = SunatZip.ReadCdr(cdr);
                var number = int.TryParse(code, out var value) ? value : -1;
                var state = number == 0 ? (notes.Count > 0 ? "OBSERVADO" : "ACEPTADO") : number >= 4000 ? "OBSERVADO" : "RECHAZADO";
                var message = string.Join(" | ", new[] { description }.Concat(notes).Where(text => !string.IsNullOrWhiteSpace(text)));
                result = new("SEND_BILL", Environment, invoiceId, null, files.NombreArchivo, null, state != "RECHAZADO", code, message, cdr, state);
            }
            else
            {
                // Códigos 2000-3999: rechazo definitivo; 0100-1999 o sin código: error de envío que puede reintentarse.
                var number = int.TryParse(reply.Code, out var value) ? value : 0;
                var state = number is >= 2000 and < 4000 ? "RECHAZADO" : null;
                result = new("SEND_BILL", Environment, invoiceId, null, files.NombreArchivo, null, false, reply.Code, reply.Message, null, state);
            }
        }
        catch (Exception error) when (error is HttpRequestException or TaskCanceledException or InvalidDataException)
        {
            result = new("SEND_BILL", Environment, invoiceId, null, files.NombreArchivo, null, false, null, "No se pudo comunicar con SUNAT: " + error.Message, null, null);
        }
        await sunat.RegisterAsync(actor, result, ct);
        return result.Estado switch
        {
            "ACEPTADO" => $"SUNAT aceptó el comprobante ({result.Mensaje}).",
            "OBSERVADO" => $"SUNAT aceptó el comprobante con observaciones: {result.Mensaje}",
            "RECHAZADO" => $"SUNAT rechazó el comprobante ({result.Codigo}): {result.Mensaje}",
            _ => $"El envío no se completó ({result.Codigo ?? "sin código"}): {result.Mensaje}. Puedes reintentar."
        };
    }

    public async Task<string> SendSummaryAsync(string actor, long summaryId, CancellationToken ct)
    {
        var summary = await sunat.GetSummaryAsync(actor, summaryId, ct) ?? throw new CommercialException("El resumen no existe.");
        if (summary.Estado != "GENERADO" || summary.Ticket is not null) throw new CommercialException("El resumen ya fue enviado; consulta su ticket.");
        var company = await parameters.GetAsync(actor, summary.FechaGeneracion, ct);
        if (!summary.TieneXml)
        {
            var document = summary.Tipo == "RA" ? UblBuilder.Voided(summary, company) : UblBuilder.Summary(summary, company);
            using var certificate = Certificate();
            var (signedXml, _) = XmlSigner.Sign(document, certificate, options.SignatureAlgorithm);
            await sunat.SaveSummaryXmlAsync(actor, summaryId, signedXml, ct);
        }
        var files = await invoices.FilesAsync(actor, null, summaryId, ct) ?? throw new CommercialException("No se encontró el XML firmado del resumen.");
        var (url, user, password) = Endpoint(company);
        SunatResult result;
        try
        {
            var reply = await client.SendSummaryAsync(url, user, password, files.NombreArchivo + ".zip", SunatZip.Pack(files.NombreArchivo, files.Xml!), ct);
            result = reply.Ok
                ? new("SEND_SUMMARY", Environment, null, summaryId, files.NombreArchivo, reply.Ticket, true, null, "Ticket " + reply.Ticket, null, "ENVIADO")
                : new("SEND_SUMMARY", Environment, null, summaryId, files.NombreArchivo, null, false, reply.Code, reply.Message, null,
                    int.TryParse(reply.Code, out var code) && code is >= 2000 and < 4000 ? "RECHAZADO" : null);
        }
        catch (Exception error) when (error is HttpRequestException or TaskCanceledException)
        {
            result = new("SEND_SUMMARY", Environment, null, summaryId, files.NombreArchivo, null, false, null, "No se pudo comunicar con SUNAT: " + error.Message, null, null);
        }
        await sunat.RegisterAsync(actor, result, ct);
        return result.Ticket is not null ? $"{(files.NombreArchivo.Contains("-RA-") ? "Comunicación de baja enviada" : "Resumen enviado")}. Ticket {result.Ticket}: consulta su estado en unos segundos." : $"El envío no se completó ({result.Codigo ?? "sin código"}): {result.Mensaje}";
    }

    public async Task<string> CheckSummaryAsync(string actor, long summaryId, CancellationToken ct)
    {
        var summary = await sunat.GetSummaryAsync(actor, summaryId, ct) ?? throw new CommercialException("El resumen no existe.");
        if (summary.Ticket is null || summary.Estado != "ENVIADO") throw new CommercialException("El resumen no tiene un ticket pendiente de consulta.");
        var company = await parameters.GetAsync(actor, summary.FechaGeneracion, ct);
        var (url, user, password) = Endpoint(company);
        var name = company.Ruc + "-" + summary.Identificador;
        SunatResult result;
        try
        {
            var reply = await client.GetStatusAsync(url, user, password, summary.Ticket, ct);
            if (!reply.Ok) result = new("GET_STATUS", Environment, null, summaryId, name, summary.Ticket, false, reply.Code, reply.Message, null, null);
            else if (reply.StatusCode == "98") result = new("GET_STATUS", Environment, null, summaryId, name, summary.Ticket, true, "98", "En proceso en SUNAT. Vuelve a consultar.", null, null);
            else if (reply.Content is { } cdr)
            {
                var (code, description, notes) = SunatZip.ReadCdr(cdr);
                var accepted = reply.StatusCode == "0" && (code == "0" || int.TryParse(code, out var number) && number >= 4000);
                var message = string.Join(" | ", new[] { description }.Concat(notes).Where(text => !string.IsNullOrWhiteSpace(text)));
                result = new("GET_STATUS", Environment, null, summaryId, name, summary.Ticket, accepted, code, message, cdr, accepted ? "ACEPTADO" : "RECHAZADO");
            }
            else result = new("GET_STATUS", Environment, null, summaryId, name, summary.Ticket, false, reply.StatusCode, "SUNAT no devolvió la constancia.", null, null);
        }
        catch (Exception error) when (error is HttpRequestException or TaskCanceledException or InvalidDataException)
        {
            result = new("GET_STATUS", Environment, null, summaryId, name, summary.Ticket, false, null, "No se pudo comunicar con SUNAT: " + error.Message, null, null);
        }
        await sunat.RegisterAsync(actor, result, ct);
        return result.Estado switch
        {
            "ACEPTADO" => $"SUNAT aceptó el {(summary.Tipo == "RA" ? "comunicado de baja" : "resumen diario")}. {result.Mensaje}",
            "RECHAZADO" => $"SUNAT rechazó el resumen ({result.Codigo}): {result.Mensaje}",
            _ => result.Mensaje ?? "Sin respuesta."
        };
    }
}
