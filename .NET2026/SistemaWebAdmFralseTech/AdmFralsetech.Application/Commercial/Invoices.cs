// Firma: FRANCO LARA - 05/12/2026 | Comprobantes (factura, boleta y nota de crédito): formulario, cálculo SUNAT por línea, detracción, cuotas, registro y repositorios.
using System.Globalization;
using AdmFralsetech.Application.Maintenance;

namespace AdmFralsetech.Application.Commercial;

public static class InvoiceTypes
{
    public static string Label(string type) => type switch { "01" => "Factura", "03" => "Boleta de venta", "07" => "Nota de crédito", _ => type };
    public static string Short(string type) => type switch { "01" => "Factura", "03" => "Boleta", "07" => "N. crédito", _ => type };
    public static string StateLabel(string state) => state switch
    {
        "BORRADOR" => "Borrador", "EMITIDO" => "Emitido", "ACEPTADO" => "Aceptado", "OBSERVADO" => "Aceptado con observaciones",
        "RECHAZADO" => "Rechazado", "BAJA_PENDIENTE" => "Baja pendiente", "ANULADO" => "Anulado", _ => state
    };
    public static string SunatLabel(string? state) => state switch
    {
        null or "PENDIENTE" => "Pendiente de envío", "ERROR" => "Error de envío (reintentar)", "ENVIADO" => "En resumen enviado",
        "ACEPTADO" => "Aceptado", "OBSERVADO" => "Aceptado con observaciones", "RECHAZADO" => "Rechazado", "ANULADO" => "Anulado", _ => state
    };
    public static readonly string[] States = ["BORRADOR", "EMITIDO", "ACEPTADO", "OBSERVADO", "RECHAZADO", "BAJA_PENDIENTE", "ANULADO"];
    public static readonly IReadOnlyList<CatalogOption> CreditNoteReasons =
    [
        new("01", "01 · Anulación de la operación"), new("02", "02 · Anulación por error en el RUC"), new("03", "03 · Corrección por error en la descripción"),
        new("04", "04 · Descuento global"), new("05", "05 · Descuento por ítem"), new("06", "06 · Devolución total"), new("07", "07 · Devolución por ítem"),
        new("08", "08 · Bonificación"), new("09", "09 · Disminución en el valor"), new("10", "10 · Otros conceptos")
    ];
    public static string CurrencyWords(string currency) => currency == "USD" ? "DÓLARES AMERICANOS" : "SOLES";
    public static string Number(string serie, long? number) => number.HasValue ? $"{serie}-{number.Value:00000000}" : $"{serie}-borrador";
}

public sealed class InvoiceForm
{
    public long? Id { get; set; }
    public string? RowVersion { get; set; }
    public string TipoComprobante { get; set; } = "01";
    public string? Serie { get; set; }
    public long? ClienteId { get; set; }
    public string? ClienteLabel { get; set; }
    public long? ContactoId { get; set; }
    public string? FechaEmision { get; set; }
    public string? FechaVencimiento { get; set; }
    public string Moneda { get; set; } = "PEN";
    public string? TipoCambio { get; set; }
    public bool PreciosIncluyenIGV { get; set; }
    public string FormaPago { get; set; } = "CONTADO";
    public string? OrdenCompra { get; set; }
    public long? CotizacionId { get; set; }
    public string? CotizacionNumero { get; set; }
    public string? Observaciones { get; set; }
    public long? ReferenciaComprobanteId { get; set; }
    public string? MotivoNotaCredito { get; set; }
    public string? SustentoNotaCredito { get; set; }
    public List<InvoiceItemForm> Items { get; set; } = [];
    public List<InvoiceInstallmentForm> Cuotas { get; set; } = [];
}

public sealed class InvoiceItemForm
{
    public long? ProductoId { get; set; }
    public string? Codigo { get; set; }
    public string? Descripcion { get; set; }
    public string UnidadMedida { get; set; } = "ZZ";
    public string? Cantidad { get; set; } = "1";
    public string? PrecioUnitario { get; set; }
    public string AfectacionIGV { get; set; } = "10";
    public string? CodigoDetraccion { get; set; }
}

public sealed class InvoiceInstallmentForm
{
    public string? FechaVencimiento { get; set; }
    public string? Monto { get; set; }
}

public sealed record InvoiceSummary(decimal Gravadas, decimal Exoneradas, decimal Inafectas, decimal Igv, decimal Total,
    string? Withholding, decimal? WithholdingPercent, decimal? WithholdingAmount, decimal? NetPending, IReadOnlyList<string> Notices);
public sealed record InvoiceBuild(string Payload, byte[]? Version, IReadOnlyList<ValidationIssue> Issues, InvoiceSummary Summary);

public static class InvoiceRules
{
    public static InvoiceBuild Build(InvoiceForm form, CommercialParameters parameters, decimal rate)
    {
        var issues = new List<ValidationIssue>();
        var notices = new List<string>();
        byte[]? version = null;
        if (form.Id.HasValue)
        {
            try { version = Convert.FromBase64String(form.RowVersion ?? ""); } catch (FormatException) { }
            if (version?.Length != 8) issues.Add(new("", "Vuelve a abrir el comprobante; falta su versión original."));
        }
        if (form.TipoComprobante is not ("01" or "03" or "07")) issues.Add(new("TipoComprobante", "Selecciona el tipo de comprobante."));
        if (!parameters.Series.Any(item => item.Tipo == form.TipoComprobante && item.Serie == form.Serie)) issues.Add(new("Serie", "Selecciona una serie activa del tipo de comprobante."));
        if (form.ClienteId is not > 0) issues.Add(new("ClienteId", "Selecciona el cliente."));
        var issued = Date(form.FechaEmision);
        if (issued is null) issues.Add(new("FechaEmision", "Indica la fecha de emisión."));
        var due = Date(form.FechaVencimiento);
        if (!string.IsNullOrWhiteSpace(form.FechaVencimiento) && due is null) issues.Add(new("FechaVencimiento", "Revisa la fecha de vencimiento."));
        if (form.Moneda is not ("PEN" or "USD")) issues.Add(new("Moneda", "Selecciona la moneda."));
        decimal? exchange = null;
        if (form.Moneda == "USD")
        {
            if (Numbers.TryParse(form.TipoCambio, 4, out var typed) && typed > 0) exchange = typed;
            else if (parameters.TipoCambio > 0) exchange = parameters.TipoCambio;
            else issues.Add(new("TipoCambio", "Registra el tipo de cambio del día para emitir en dólares."));
        }
        if (form.FormaPago is not ("CONTADO" or "CREDITO")) issues.Add(new("FormaPago", "Selecciona la forma de pago."));
        if (form.TipoComprobante == "07")
        {
            if (form.ReferenciaComprobanteId is not > 0) issues.Add(new("ReferenciaComprobanteId", "Selecciona el comprobante que modifica la nota de crédito."));
            if (string.IsNullOrWhiteSpace(form.MotivoNotaCredito)) issues.Add(new("MotivoNotaCredito", "Selecciona el motivo de la nota de crédito."));
            if (string.IsNullOrWhiteSpace(form.SustentoNotaCredito)) issues.Add(new("SustentoNotaCredito", "Describe el sustento de la nota de crédito."));
            form.FormaPago = "CONTADO";
        }
        Limit(issues, "OrdenCompra", form.OrdenCompra, 30); Limit(issues, "Observaciones", form.Observaciones, 1000); Limit(issues, "SustentoNotaCredito", form.SustentoNotaCredito, 500);

        var rows = form.Items.Where(item => !string.IsNullOrWhiteSpace(item.Descripcion) || !string.IsNullOrWhiteSpace(item.PrecioUnitario)).ToList();
        if (rows.Count == 0) issues.Add(new("Items", "Agrega al menos un ítem."));
        if (rows.Count > 200) issues.Add(new("Items", "El comprobante admite hasta 200 ítems."));
        var items = new List<object>();
        var lines = new List<(SaleLine Line, string Affectation, string? Withholding)>();
        for (var index = 0; index < rows.Count; index++)
        {
            var item = rows[index];
            var label = $"Ítem {index + 1}: ";
            if (string.IsNullOrWhiteSpace(item.Descripcion)) issues.Add(new("Items", label + "escribe la descripción."));
            Limit(issues, "Items", item.Descripcion, 500, label); Limit(issues, "Items", item.Codigo, 40, label);
            if (!Numbers.TryParse(item.Cantidad, 4, out var quantity) || quantity <= 0) issues.Add(new("Items", label + "la cantidad debe ser mayor que cero."));
            if (!Numbers.TryParse(item.PrecioUnitario, 4, out var price) || price <= 0) issues.Add(new("Items", label + "el precio unitario debe ser mayor que cero."));
            var withholding = string.IsNullOrWhiteSpace(item.CodigoDetraccion) ? null : item.CodigoDetraccion;
            if (withholding is not null && form.TipoComprobante != "01") withholding = null;
            var line = SaleLine.Calculate(quantity, price, form.PreciosIncluyenIGV, item.AfectacionIGV, rate);
            lines.Add((line, item.AfectacionIGV, withholding));
            items.Add(new
            {
                ProductoId = item.ProductoId > 0 ? item.ProductoId : null, Codigo = Clean(item.Codigo), Descripcion = Clean(item.Descripcion), item.UnidadMedida,
                Cantidad = quantity, line.ValorUnitario, line.PrecioUnitario, item.AfectacionIGV, line.ValorVenta, line.Igv, line.Importe, CodigoDetraccion = withholding
            });
        }
        var taxed = lines.Where(item => item.Affectation.StartsWith('1')).Sum(item => item.Line.ValorVenta);
        var exempt = lines.Where(item => item.Affectation.StartsWith('2')).Sum(item => item.Line.ValorVenta);
        var unaffected = lines.Where(item => item.Affectation.StartsWith('3') || item.Affectation == "40").Sum(item => item.Line.ValorVenta);
        var tax = lines.Sum(item => item.Line.Igv);
        var total = taxed + exempt + unaffected + tax;

        // Detracción: factura con algún ítem afecto y total en soles mayor al monto mínimo; se aplica el mayor porcentaje.
        string? code = null; decimal? percent = null, amount = null;
        var candidates = lines.Where(item => item.Withholding is not null).Select(item => parameters.Withholding(item.Withholding)).Where(item => item is not null).ToList();
        if (form.TipoComprobante == "01" && candidates.Count > 0)
        {
            var chosen = candidates.OrderByDescending(item => item!.Porcentaje).First()!;
            var totalSoles = form.Moneda == "PEN" ? total : Numbers.Round2(total * (exchange ?? 0));
            if (totalSoles > chosen.MontoMinimo)
            {
                code = chosen.Codigo; percent = chosen.Porcentaje;
                amount = Math.Round(totalSoles * chosen.Porcentaje / 100, 0, MidpointRounding.AwayFromZero);
                if (string.IsNullOrWhiteSpace(parameters.CuentaDetraccion)) issues.Add(new("", "Registra la cuenta de detracciones del Banco de la Nación en los datos de la empresa."));
            }
            else notices.Add($"El total no supera S/ {chosen.MontoMinimo:N2}: no corresponde detracción.");
        }
        decimal? net = null;
        if (form.FormaPago == "CREDITO")
        {
            var withheld = amount is null ? 0 : form.Moneda == "PEN" ? amount.Value : Numbers.Round2(amount.Value / (exchange ?? 1));
            net = total - withheld;
        }

        var installments = new List<object>();
        if (form.FormaPago == "CREDITO")
        {
            var given = form.Cuotas.Where(item => !string.IsNullOrWhiteSpace(item.Monto) || !string.IsNullOrWhiteSpace(item.FechaVencimiento)).ToList();
            if (given.Count == 0 && due is not null && net > 0) given.Add(new() { FechaVencimiento = form.FechaVencimiento, Monto = Numbers.Plain(net.Value) });
            if (given.Count == 0) issues.Add(new("Cuotas", "Registra al menos una cuota o la fecha de vencimiento del crédito."));
            var sum = 0m;
            foreach (var installment in given)
            {
                var date = Date(installment.FechaVencimiento);
                if (date is null || issued is not null && date <= issued) issues.Add(new("Cuotas", "Cada cuota necesita un vencimiento posterior a la emisión."));
                if (!Numbers.TryParse(installment.Monto, 2, out var value) || value <= 0) issues.Add(new("Cuotas", "Cada cuota necesita un monto mayor que cero."));
                sum += value;
                installments.Add(new { FechaVencimiento = date?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), Monto = value });
            }
            if (given.Count > 0 && sum != net) issues.Add(new("Cuotas", $"Las cuotas suman {sum:N2} y deben sumar el neto pendiente de pago ({net:N2})."));
        }
        if (form.TipoComprobante == "03" && (form.Moneda == "PEN" ? total : total * (exchange ?? 0)) > 700)
            notices.Add("Boleta mayor a S/ 700: el cliente debe estar identificado con DNI, CE o RUC.");

        var payload = Json.Write(new
        {
            form.TipoComprobante, form.Serie, form.ClienteId, ContactoId = form.ContactoId > 0 ? form.ContactoId : null,
            FechaEmision = issued?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), FechaVencimiento = due?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
            form.Moneda, TipoCambio = exchange, form.FormaPago, TipoOperacion = code is null ? "0101" : "1001", OrdenCompra = Clean(form.OrdenCompra),
            CotizacionId = form.CotizacionId > 0 ? form.CotizacionId : null, Observaciones = Clean(form.Observaciones),
            OperacionesGravadas = taxed, OperacionesExoneradas = exempt, OperacionesInafectas = unaffected, Igv = tax, Total = total,
            MontoLetras = AmountInWords.Write(total, InvoiceTypes.CurrencyWords(form.Moneda)),
            CodigoDetraccion = code, PorcentajeDetraccion = percent, MontoDetraccion = amount, MontoNetoPendiente = net,
            ReferenciaComprobanteId = form.TipoComprobante == "07" ? form.ReferenciaComprobanteId : null,
            MotivoNotaCredito = form.TipoComprobante == "07" ? Clean(form.MotivoNotaCredito) : null,
            SustentoNotaCredito = form.TipoComprobante == "07" ? Clean(form.SustentoNotaCredito) : null,
            Avisos = notices.Count == 0 ? null : string.Join(" ", notices), Items = items, Cuotas = installments
        });
        return new(payload, version, issues, new(taxed, exempt, unaffected, tax, total, code, percent, amount, net, notices));
    }

    private static DateOnly? Date(string? text) => DateOnly.TryParseExact(text, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var date) ? date : null;
    private static string? Clean(string? text) => string.IsNullOrWhiteSpace(text) ? null : text.Trim();
    private static void Limit(List<ValidationIssue> issues, string field, string? text, int max, string prefix = "")
    {
        if (text?.Trim().Length > max) issues.Add(new(field, $"{prefix}el texto supera {max} caracteres."));
    }
}

public sealed record InvoiceRow(long Id, string TipoComprobante, string Serie, long? Numero, DateOnly FechaEmision, string ClienteNumeroDocumento, string ClienteNombre,
    string Moneda, string Simbolo, decimal Total, string Estado, string? EstadoSunat, DateTimeOffset FechaRegistro, string UsuarioRegistro,
    DateTimeOffset? FechaActualizacion, string? UsuarioActualizacion);
public sealed record InvoicePage(IReadOnlyList<InvoiceRow> Rows, long Total, int Page, IReadOnlyDictionary<string, long> ByState);

public sealed class InvoiceRecord
{
    public long Id { get; set; }
    public string TipoComprobante { get; set; } = "01";
    public string TipoDescripcion { get; set; } = "";
    public string Serie { get; set; } = "";
    public long? Numero { get; set; }
    public string Estado { get; set; } = "";
    public DateOnly FechaEmision { get; set; }
    public DateOnly? FechaVencimiento { get; set; }
    public long ClienteId { get; set; }
    public long? ContactoId { get; set; }
    public string ClienteTipoDocumento { get; set; } = "";
    public string ClienteTipoDocumentoLabel { get; set; } = "";
    public string ClienteNumeroDocumento { get; set; } = "";
    public string ClienteNombre { get; set; } = "";
    public string? ClienteDireccion { get; set; }
    public string? ClienteCorreo { get; set; }
    public string ClienteCodigo { get; set; } = "";
    public string Moneda { get; set; } = "PEN";
    public string MonedaSimbolo { get; set; } = "S/";
    public string MonedaLetras { get; set; } = "SOLES";
    public decimal? TipoCambio { get; set; }
    public string FormaPago { get; set; } = "CONTADO";
    public string TipoOperacion { get; set; } = "0101";
    public string? OrdenCompra { get; set; }
    public long? CotizacionId { get; set; }
    public string? CotizacionNumero { get; set; }
    public string? Observaciones { get; set; }
    public decimal TasaIGV { get; set; }
    public decimal OperacionesGravadas { get; set; }
    public decimal OperacionesExoneradas { get; set; }
    public decimal OperacionesInafectas { get; set; }
    public decimal Igv { get; set; }
    public decimal Total { get; set; }
    public string? MontoLetras { get; set; }
    public string? CodigoDetraccion { get; set; }
    public string? DetraccionDescripcion { get; set; }
    public decimal? PorcentajeDetraccion { get; set; }
    public decimal? MontoDetraccion { get; set; }
    public string? CuentaDetraccion { get; set; }
    public decimal? MontoNetoPendiente { get; set; }
    public long? ReferenciaComprobanteId { get; set; }
    public string? ReferenciaTipo { get; set; }
    public string? ReferenciaSerie { get; set; }
    public long? ReferenciaNumero { get; set; }
    public DateOnly? ReferenciaFecha { get; set; }
    public string? MotivoNotaCredito { get; set; }
    public string? MotivoDescripcion { get; set; }
    public string? SustentoNotaCredito { get; set; }
    public string? Avisos { get; set; }
    public string? NombreArchivo { get; set; }
    public string? HashFirma { get; set; }
    public bool TieneXml { get; set; }
    public bool TieneCdr { get; set; }
    public string? EstadoSunat { get; set; }
    public string? CodigoRespuesta { get; set; }
    public string? MensajeRespuesta { get; set; }
    public DateTimeOffset? FechaEnvio { get; set; }
    public int Intentos { get; set; }
    public string VersionFila { get; set; } = "";
    public DateTimeOffset FechaRegistro { get; set; }
    public string UsuarioRegistro { get; set; } = "";
    public DateTimeOffset? FechaActualizacion { get; set; }
    public string? UsuarioActualizacion { get; set; }
    public List<InvoiceItemRecord> Items { get; set; } = [];
    public List<InvoiceInstallmentRecord> Cuotas { get; set; } = [];
    public List<InvoiceNoteRecord> Notas { get; set; } = [];
    public List<SunatSendRecord> Envios { get; set; } = [];
    public List<QuotationEvent> Historial { get; set; } = [];

    public string NumeroCompleto => InvoiceTypes.Number(Serie, Numero);
    public string ReferenciaCompleta => ReferenciaSerie is null ? "" : InvoiceTypes.Number(ReferenciaSerie, ReferenciaNumero);
    /// <summary>Boletas y sus notas (serie B) se informan con resumen diario; facturas y sus notas, una por una.</summary>
    public bool ViaResumen => Serie.StartsWith('B');
}

public sealed record InvoiceItemRecord(int Orden, long? ProductoId, string? Codigo, string Descripcion, string UnidadMedida, decimal Cantidad, decimal ValorUnitario,
    decimal PrecioUnitario, string AfectacionIGV, decimal ValorVenta, decimal Igv, decimal Importe, string? CodigoDetraccion);
public sealed record InvoiceInstallmentRecord(int Numero, DateOnly FechaVencimiento, decimal Monto);
public sealed record InvoiceNoteRecord(long Id, string Serie, long? Numero, string Estado, decimal Total);
public sealed record SunatSendRecord(string Operacion, string Ambiente, string? Ticket, bool Exitoso, string? CodigoRespuesta, string? Mensaje, DateTimeOffset FechaRegistro);
public sealed record InvoiceReference(long Id, string TipoComprobante, string Serie, long Numero, DateOnly FechaEmision, string Moneda, decimal Total, decimal Saldo);
public sealed record ElectronicFiles(string NombreArchivo, string? Xml, byte[]? Cdr);

public interface IInvoiceRepository
{
    Task<InvoicePage> ListAsync(string actor, string? search, string? type, string? state, DateOnly? from, DateOnly? to, int page, CancellationToken ct);
    Task<InvoiceRecord?> GetAsync(string actor, long id, CancellationToken ct);
    Task<long> SaveAsync(string actor, long? id, byte[]? version, string payload, CancellationToken ct);
    Task<long> EmitAsync(string actor, long id, byte[] version, CancellationToken ct);
    Task SaveXmlAsync(string actor, long id, string hash, string xml, CancellationToken ct);
    Task<ElectronicFiles?> FilesAsync(string actor, long? id, long? summaryId, CancellationToken ct);
    Task<IReadOnlyList<InvoiceReference>> ReferencesAsync(string actor, long clientId, CancellationToken ct);
}
