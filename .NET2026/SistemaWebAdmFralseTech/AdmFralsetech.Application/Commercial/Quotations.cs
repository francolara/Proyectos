// Firma: FRANCO LARA - 05/12/2026 | Cotizaciones: formulario, reglas (ítems, opcionales, hitos que suman 100 %, totales con o sin IGV), registro y repositorio.
using System.Globalization;
using AdmFralsetech.Application.Maintenance;

namespace AdmFralsetech.Application.Commercial;

public static class QuotationStates
{
    public static string Label(string state) => state switch
    {
        "BORRADOR" => "Borrador", "ENVIADA" => "Enviada", "ACEPTADA" => "Aceptada", "RECHAZADA" => "Rechazada",
        "VENCIDA" => "Vencida", "FACTURADA" => "Facturada", "REEMPLAZADA" => "Reemplazada", _ => state
    };
    public static readonly string[] Filter = ["BORRADOR", "ENVIADA", "ACEPTADA", "RECHAZADA", "VENCIDA", "FACTURADA"];
    public static string Modality(string code) => code switch { "HORA" => "Por hora", "MENSUAL" => "Mensual", _ => "Precio fijo" };
}

public sealed class QuotationForm
{
    public long? Id { get; set; }
    public string? RowVersion { get; set; }
    public long? ClienteId { get; set; }
    public string? ClienteLabel { get; set; }
    public long? ContactoId { get; set; }
    public string? FechaEmision { get; set; }
    public int? ValidezDias { get; set; }
    public string Moneda { get; set; } = "PEN";
    public bool PreciosIncluyenIGV { get; set; }
    public string? Asunto { get; set; }
    public string? Resumen { get; set; }
    public string? CondicionesPago { get; set; }
    public string? PlazoEntrega { get; set; }
    public string? Consideraciones { get; set; }
    public string? NombreFirmante { get; set; }
    public string? CargoFirmante { get; set; }
    public List<QuotationItemForm> Items { get; set; } = [];
    public List<QuotationMilestoneForm> Hitos { get; set; } = [];
    public List<QuotationSectionForm> Secciones { get; set; } = [];
}

public sealed class QuotationItemForm
{
    public string? Seccion { get; set; }
    public long? ProductoId { get; set; }
    public string? Descripcion { get; set; }
    public string? DescripcionLarga { get; set; }
    public string Modalidad { get; set; } = "FIJO";
    public string? Cantidad { get; set; } = "1";
    public string UnidadMedida { get; set; } = "ZZ";
    public string? PrecioUnitario { get; set; }
    public string AfectacionIGV { get; set; } = "10";
    public string? CodigoDetraccion { get; set; }
    public bool Opcional { get; set; }
}

public sealed class QuotationMilestoneForm
{
    public string? Descripcion { get; set; }
    public string? Porcentaje { get; set; }
}

public sealed class QuotationSectionForm
{
    public string? Titulo { get; set; }
    public string? Contenido { get; set; }
}

public sealed record QuotationTotals(decimal Subtotal, decimal Igv, decimal Total);
public sealed record QuotationBuild(string Payload, byte[]? Version, IReadOnlyList<ValidationIssue> Issues, QuotationTotals Totals);

public static class QuotationRules
{
    public static readonly string[] DefaultSections = ["Alcance", "Entregables", "Cronograma", "Supuestos y exclusiones", "Garantía y soporte"];

    public static QuotationTotals Totals(IEnumerable<(decimal Amount, string Affectation, bool Optional)> items, bool includesTax, decimal rate)
    {
        var billable = items.Where(item => !item.Optional).ToList();
        var taxed = billable.Where(item => SaleLine.Taxed(item.Affectation)).Sum(item => item.Amount);
        var other = billable.Where(item => !SaleLine.Taxed(item.Affectation)).Sum(item => item.Amount);
        if (includesTax)
        {
            var taxedBase = Numbers.Round2(taxed / (1 + rate));
            return new(taxedBase + other, taxed - taxedBase, taxed + other);
        }
        var tax = Numbers.Round2(taxed * rate);
        return new(taxed + other, tax, taxed + other + tax);
    }

    public static QuotationBuild Build(QuotationForm form, decimal rate)
    {
        var issues = new List<ValidationIssue>();
        byte[]? version = null;
        if (form.Id.HasValue)
        {
            try { version = Convert.FromBase64String(form.RowVersion ?? ""); } catch (FormatException) { }
            if (version?.Length != 8) issues.Add(new("", "Vuelve a abrir la cotización; falta su versión original."));
        }
        if (form.ClienteId is not > 0) issues.Add(new("ClienteId", "Selecciona el cliente."));
        if (!DateOnly.TryParseExact(form.FechaEmision, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out _))
            issues.Add(new("FechaEmision", "Indica la fecha de emisión."));
        if (form.ValidezDias is not (>= 1 and <= 365)) issues.Add(new("ValidezDias", "La validez debe estar entre 1 y 365 días."));
        if (form.Moneda is not ("PEN" or "USD")) issues.Add(new("Moneda", "Selecciona la moneda."));
        if (string.IsNullOrWhiteSpace(form.Asunto)) issues.Add(new("Asunto", "Escribe el asunto de la cotización."));
        Limit(issues, "Asunto", form.Asunto, 250); Limit(issues, "Resumen", form.Resumen, 4000);
        Limit(issues, "CondicionesPago", form.CondicionesPago, 1000); Limit(issues, "PlazoEntrega", form.PlazoEntrega, 500);
        Limit(issues, "Consideraciones", form.Consideraciones, 20000);
        Limit(issues, "NombreFirmante", form.NombreFirmante, 150); Limit(issues, "CargoFirmante", form.CargoFirmante, 150);

        var items = new List<object>();
        var amounts = new List<(decimal, string, bool)>();
        var rows = form.Items.Where(item => !string.IsNullOrWhiteSpace(item.Descripcion) || !string.IsNullOrWhiteSpace(item.PrecioUnitario)).ToList();
        if (rows.Count == 0) issues.Add(new("Items", "Agrega al menos un ítem."));
        if (rows.Count > 200) issues.Add(new("Items", "La cotización admite hasta 200 ítems."));
        for (var index = 0; index < rows.Count; index++)
        {
            var item = rows[index];
            var line = $"Ítem {index + 1}: ";
            if (string.IsNullOrWhiteSpace(item.Descripcion)) issues.Add(new("Items", line + "escribe la descripción."));
            Limit(issues, "Items", item.Descripcion, 250, line); Limit(issues, "Items", item.DescripcionLarga, 4000, line); Limit(issues, "Items", item.Seccion, 150, line);
            if (!Numbers.TryParse(item.Cantidad, 4, out var quantity) || quantity <= 0) issues.Add(new("Items", line + "la cantidad debe ser mayor que cero."));
            if (!Numbers.TryParse(item.PrecioUnitario, 4, out var price) || price < 0) issues.Add(new("Items", line + "revisa el precio unitario."));
            if (item.Modalidad is not ("FIJO" or "HORA" or "MENSUAL")) issues.Add(new("Items", line + "selecciona la modalidad."));
            var amount = Numbers.Round2(quantity * price);
            amounts.Add((amount, item.AfectacionIGV, item.Opcional));
            items.Add(new
            {
                Seccion = Clean(item.Seccion), item.ProductoId, Descripcion = Clean(item.Descripcion), DescripcionLarga = Clean(item.DescripcionLarga),
                item.Modalidad, Cantidad = quantity, item.UnidadMedida, PrecioUnitario = price, Importe = amount, item.AfectacionIGV,
                CodigoDetraccion = Clean(item.CodigoDetraccion), item.Opcional
            });
        }
        if (rows.Count > 0 && rows.All(item => item.Opcional)) issues.Add(new("Items", "Al menos un ítem no debe ser opcional."));

        var milestones = new List<object>();
        var percentages = 0m;
        foreach (var milestone in form.Hitos.Where(item => !string.IsNullOrWhiteSpace(item.Descripcion) || !string.IsNullOrWhiteSpace(item.Porcentaje)))
        {
            if (string.IsNullOrWhiteSpace(milestone.Descripcion)) issues.Add(new("Hitos", "Cada hito necesita una descripción."));
            if (!Numbers.TryParse(milestone.Porcentaje, 2, out var percentage) || percentage is <= 0 or > 100) issues.Add(new("Hitos", "Cada hito necesita un porcentaje entre 0 y 100."));
            percentages += percentage;
            milestones.Add(new { Descripcion = Clean(milestone.Descripcion), Porcentaje = percentage });
        }
        if (milestones.Count > 0 && percentages != 100) issues.Add(new("Hitos", $"Los hitos de pago suman {percentages:0.##} %; deben sumar 100 %."));

        var sections = new List<object>();
        foreach (var section in form.Secciones.Where(item => !string.IsNullOrWhiteSpace(item.Contenido)))
        {
            if (string.IsNullOrWhiteSpace(section.Titulo)) issues.Add(new("Secciones", "Cada sección con contenido necesita un título."));
            Limit(issues, "Secciones", section.Contenido, 4000);
            sections.Add(new { Titulo = Clean(section.Titulo), Contenido = Clean(section.Contenido) });
        }

        var totals = Totals(amounts, form.PreciosIncluyenIGV, rate);
        var payload = Json.Write(new
        {
            form.ClienteId, ContactoId = form.ContactoId > 0 ? form.ContactoId : null, form.FechaEmision, form.ValidezDias, form.Moneda, form.PreciosIncluyenIGV,
            Asunto = Clean(form.Asunto), Resumen = Clean(form.Resumen), CondicionesPago = Clean(form.CondicionesPago), PlazoEntrega = Clean(form.PlazoEntrega),
            Consideraciones = Clean(form.Consideraciones), NombreFirmante = Clean(form.NombreFirmante), CargoFirmante = Clean(form.CargoFirmante),
            totals.Subtotal, totals.Igv, totals.Total, Items = items, Hitos = milestones, Secciones = sections
        });
        return new(payload, version, issues, totals);
    }

    private static string? Clean(string? text) => string.IsNullOrWhiteSpace(text) ? null : text.Trim();
    private static void Limit(List<ValidationIssue> issues, string field, string? text, int max, string prefix = "")
    {
        if (text?.Trim().Length > max) issues.Add(new(field, $"{prefix}el texto supera {max} caracteres."));
    }
}

public sealed record QuotationRow(long Id, string Numero, int Version, DateOnly FechaEmision, DateOnly FechaVencimiento, string Estado,
    string ClienteCodigo, string ClienteNombre, string Asunto, string Moneda, string Simbolo, decimal Total,
    DateTimeOffset FechaRegistro, string UsuarioRegistro, DateTimeOffset? FechaActualizacion, string? UsuarioActualizacion);
public sealed record QuotationPage(IReadOnlyList<QuotationRow> Rows, long Total, int Page, IReadOnlyDictionary<string, long> ByState);

public sealed class QuotationRecord
{
    public long Id { get; set; }
    public string Numero { get; set; } = "";
    public int Version { get; set; }
    public bool Vigente { get; set; }
    public string Estado { get; set; } = "";
    public string EstadoRegistrado { get; set; } = "";
    public long ClienteId { get; set; }
    public long? ContactoId { get; set; }
    public DateOnly FechaEmision { get; set; }
    public int ValidezDias { get; set; }
    public DateOnly FechaVencimiento { get; set; }
    public string Moneda { get; set; } = "PEN";
    public string MonedaSimbolo { get; set; } = "S/";
    public string MonedaLetras { get; set; } = "SOLES";
    public bool PreciosIncluyenIGV { get; set; }
    public decimal TasaIGV { get; set; }
    public string Asunto { get; set; } = "";
    public string? Resumen { get; set; }
    public string? CondicionesPago { get; set; }
    public string? PlazoEntrega { get; set; }
    public string? Consideraciones { get; set; }
    public string? NombreFirmante { get; set; }
    public string? CargoFirmante { get; set; }
    public decimal Subtotal { get; set; }
    public decimal Igv { get; set; }
    public decimal Total { get; set; }
    public string? CodigoDetraccion { get; set; }
    public decimal? PorcentajeDetraccion { get; set; }
    public string? MotivoEstado { get; set; }
    public string VersionFila { get; set; } = "";
    public string ClienteCodigo { get; set; } = "";
    public string ClienteTipoDocumento { get; set; } = "";
    public string ClienteTipoDocumentoLabel { get; set; } = "";
    public string? ClienteNumeroDocumento { get; set; }
    public string ClienteNombre { get; set; } = "";
    public string? ClienteDireccion { get; set; }
    public string? ContactoNombre { get; set; }
    public string? ContactoCargo { get; set; }
    public string? ContactoCorreo { get; set; }
    public string? ContactoTelefono { get; set; }
    public DateTimeOffset FechaRegistro { get; set; }
    public string UsuarioRegistro { get; set; } = "";
    public DateTimeOffset? FechaActualizacion { get; set; }
    public string? UsuarioActualizacion { get; set; }
    public List<QuotationItemRecord> Items { get; set; } = [];
    public List<QuotationMilestoneRecord> Hitos { get; set; } = [];
    public List<QuotationSectionRecord> Secciones { get; set; } = [];
    public List<QuotationVersionRecord> Versiones { get; set; } = [];
    public List<LinkedInvoiceRecord> Comprobantes { get; set; } = [];
    public List<QuotationEvent> Historial { get; set; } = [];

    public string Titulo => $"{Numero} · v{Version}";
    public bool Editable => Vigente && EstadoRegistrado == "BORRADOR";
}

public sealed record QuotationItemRecord(int Orden, string? Seccion, long? ProductoId, string? ProductoCodigo, string Descripcion, string? DescripcionLarga,
    string Modalidad, decimal Cantidad, string UnidadMedida, decimal PrecioUnitario, decimal Importe, string AfectacionIGV, string? CodigoDetraccion, bool Opcional);
public sealed record QuotationMilestoneRecord(int Orden, string Descripcion, decimal Porcentaje, long? ComprobanteId);
public sealed record QuotationSectionRecord(int Orden, string Titulo, string Contenido);
public sealed record QuotationVersionRecord(long Id, int Version, string Estado, DateOnly FechaEmision, decimal Total);
public sealed record LinkedInvoiceRecord(long Id, string TipoComprobante, string Serie, long? Numero, string Estado, decimal Total);
public sealed record QuotationEvent(string Accion, string Usuario, DateTimeOffset FechaRegistro, string? EstadoAnterior, string? EstadoNuevo, string? Motivo);

public interface IQuotationRepository
{
    Task<QuotationPage> ListAsync(string actor, string? search, string? state, long? clientId, int page, CancellationToken ct);
    Task<QuotationRecord?> GetAsync(string actor, long id, CancellationToken ct);
    Task<long> SaveAsync(string actor, long? id, byte[]? version, string payload, CancellationToken ct);
    Task ChangeStateAsync(string actor, long id, byte[] version, string state, string? reason, CancellationToken ct);
    Task<long> NewVersionAsync(string actor, long id, byte[] version, CancellationToken ct);
}
