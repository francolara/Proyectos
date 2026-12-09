namespace AdmFralsetech.Application.Maintenance;

// Firma: FRANCO LARA - 05/12/2026 | Configuración del emisor FralseTech: identificación, cotización, firma, detracciones y ambiente SUNAT.
// Modificado: FRANCO LARA - 08/12/2026 | Cuentas bancarias (texto libre) para la impresión de la cotización.
public static class CompanySettings
{
    public const string DefaultSubtitle = "DESARROLLO DE SOFTWARE, SOPORTE TÉCNICO, INFRAESTRUCTURA Y CONSULTORÍA TI";
    public static IReadOnlyList<CatalogOption> SunatEnvironments { get; } = [new("BETA", "Beta (pruebas SUNAT)"), new("PRODUCCION", "Producción")];
    public static IReadOnlyList<CatalogOption> SeriesTypes { get; } = [new("01", "Factura"), new("03", "Boleta de venta"), new("07", "Nota de crédito")];

    public static EntityDefinition Definition { get; } = new("empresa", "Configuración", "ConfiguracionEmpresa", "CONFIGURACION",
    [
        new("Ruc", "RUC", "Text", true, 11),
        new("RazonSocial", "Razón social", "Text", true, 200),
        new("NombreComercial", "Nombre comercial", "Text", false, 200),
        new("Direccion", "Dirección fiscal", "Text", false, 300),
        new("CodigoUbigeo", "Ubigeo", "Ubigeo", false, 6),
        new("CodigoEstablecimiento", "Código de establecimiento SUNAT", "Text", true, 4, Default: "0000", Hint: "0000 para el domicilio fiscal."),
        new("Telefono", "Teléfono", "Text", false, 50),
        new("Correo", "Correo electrónico", "Email", false, 256),
        new("Web", "Sitio web", "Text", false, 200),
        new("SubtituloCotizacion", "Subtítulo del encabezado", "LongText", false, 2000, Hint: "Se muestra bajo la razón social en cotizaciones."),
        new("ValidezCotizacionDias", "Validez de la cotización (días)", "Integer", true, 3, Default: "15"),
        new("NombreFirmante", "Firmante predeterminado", "Text", false, 150),
        new("CargoFirmante", "Cargo del firmante", "Text", false, 150),
        new("ConsideracionesCotizacion", "Consideraciones predeterminadas", "LongText", false, 20000),
        new("CuentasBancarias", "Cuentas bancarias de la empresa", "LongText", false, 1000, Hint: "Texto libre que se imprime en la cotización. Una cuenta por línea, por ejemplo: BCP Soles Cta. Cte. 191-1234567-0-12 · CCI 002-191-001234567012-55."),
        new("CuentaDetraccion", "Cuenta de detracciones (Banco de la Nación)", "Text", false, 30),
        new("AmbienteSunat", "Ambiente SUNAT", "Select", true, 12, Default: "BETA", Catalog: "SunatEnvironment")
    ], null);

    public static readonly string[] QuotationFields = ["SubtituloCotizacion", "ValidezCotizacionDias", "NombreFirmante", "CargoFirmante", "ConsideracionesCotizacion", "CuentasBancarias"];
    public static readonly string[] SunatFields = ["CodigoEstablecimiento", "CuentaDetraccion", "AmbienteSunat"];
}
public sealed record BudgetSignatureOption(long FirmaId, string Nombre, string ArchivoJson, bool Predeterminada, bool Activo);
public sealed record DocumentSeries(string Tipo, string Serie);
public sealed record QuotationNumbering(string Prefijo, bool IncluyeAnio, bool ReiniciaAnual, int Digitos, int Anio, long Ultimo, string VersionFila, DateTimeOffset? FechaActualizacion, string? UsuarioActualizacion)
{
    public string Preview(long number) => Prefijo + "-" + (IncluyeAnio ? Anio + "-" : "") + number.ToString().PadLeft(Digitos, '0');
}

public interface ICompanySettingsRepository
{
    Task<QuotationNumbering?> GetQuotationNumberingAsync(string actor, CancellationToken ct);
    Task SaveQuotationNumberingAsync(string actor, string payload, byte[] expectedVersion, CancellationToken ct);
    Task<IReadOnlyList<BudgetSignatureOption>> ListBudgetSignaturesAsync(string actor, CancellationToken ct);
    Task SaveBudgetSignatureAsync(string actor, string? name, string? payload, bool defaultSignature, long? id, bool? active, CancellationToken ct);
    Task<IReadOnlyList<DocumentSeries>> ListSeriesAsync(string actor, CancellationToken ct);
    Task AddSeriesAsync(string actor, string type, string series, CancellationToken ct);
    Task<RecordSnapshot?> GetAsync(string actor, int page, CancellationToken ct);
    Task SaveAsync(string actor, string payload, byte[]? expectedVersion, CancellationToken ct);
    Task SaveSignatureAsync(string actor, string payload, byte[] expectedVersion, CancellationToken ct);
}
