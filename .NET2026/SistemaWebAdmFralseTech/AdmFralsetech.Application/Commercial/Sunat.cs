// Firma: FRANCO LARA - 05/12/2026 | Facturación electrónica SUNAT: bandeja de pendientes, resúmenes diarios y bajas, registro de envíos y servicio de firma y envío.
namespace AdmFralsetech.Application.Commercial;

public sealed record SunatPendingInvoice(long Id, string TipoComprobante, string Serie, long Numero, DateOnly FechaEmision, string ClienteNombre, string Moneda,
    decimal Total, string Estado, string? EstadoSunat, bool TieneXml, int Intentos, string? CodigoRespuesta, string? MensajeRespuesta)
{
    public bool ViaResumen => Serie.StartsWith('B');
}
public sealed record SunatSummaryRow(long Id, string Tipo, string Identificador, DateOnly FechaReferencia, DateOnly FechaGeneracion, string Estado, string? Ticket,
    string? CodigoRespuesta, string? MensajeRespuesta, bool TieneXml, int Lineas);
public sealed record SunatInbox(IReadOnlyList<SunatPendingInvoice> Pending, IReadOnlyList<SunatSummaryRow> Summaries, IReadOnlyDictionary<string, long> ByState);

public sealed class SunatSummaryRecord
{
    public long Id { get; set; }
    public string Tipo { get; set; } = "RC";
    public string Identificador { get; set; } = "";
    public DateOnly FechaReferencia { get; set; }
    public DateOnly FechaGeneracion { get; set; }
    public string Estado { get; set; } = "";
    public string? Ticket { get; set; }
    public bool TieneXml { get; set; }
    public List<SunatSummaryLine> Lineas { get; set; } = [];
}

public sealed record SunatSummaryLine(int Linea, string CodigoEstado, string? Motivo, long ComprobanteId, string TipoComprobante, string Serie, long Numero,
    string ClienteTipoDocumento, string ClienteNumeroDocumento, string Moneda, decimal Total, decimal OperacionesGravadas, decimal OperacionesExoneradas,
    decimal OperacionesInafectas, decimal Igv, string Estado, string? ReferenciaTipo, string? ReferenciaSerie, long? ReferenciaNumero, decimal TasaIGV = 0.18m);

/// <summary>Resultado de una operación con SUNAT para registrar en la bitácora.</summary>
public sealed record SunatResult(string Operacion, string Ambiente, long? ComprobanteId, long? ResumenId, string NombreArchivo, string? Ticket, bool Exitoso,
    string? Codigo, string? Mensaje, byte[]? Cdr, string? Estado);

public interface ISunatRepository
{
    Task<SunatInbox> InboxAsync(string actor, CancellationToken ct);
    Task RegisterAsync(string actor, SunatResult result, CancellationToken ct);
    Task<long> GenerateSummaryAsync(string actor, DateOnly date, CancellationToken ct);
    Task<long?> RequestVoidAsync(string actor, long invoiceId, byte[] version, string reason, CancellationToken ct);
    Task<SunatSummaryRecord?> GetSummaryAsync(string actor, long id, CancellationToken ct);
    Task SaveSummaryXmlAsync(string actor, long id, string xml, CancellationToken ct);
}

/// <summary>Firma (XML UBL 2.1) y envío a SUNAT de comprobantes, resúmenes diarios y comunicaciones de baja.</summary>
public interface IElectronicInvoicing
{
    bool Configured { get; }
    string Environment { get; }
    Task<string> SignInvoiceAsync(string actor, long invoiceId, CancellationToken ct);
    Task<string> SendInvoiceAsync(string actor, long invoiceId, CancellationToken ct);
    Task<string> SendSummaryAsync(string actor, long summaryId, CancellationToken ct);
    Task<string> CheckSummaryAsync(string actor, long summaryId, CancellationToken ct);
}
