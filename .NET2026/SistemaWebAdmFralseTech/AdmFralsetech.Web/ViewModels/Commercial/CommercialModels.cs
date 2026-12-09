// Firma: FRANCO LARA - 05/12/2026 | Modelos de pantalla de cotizaciones y comprobantes: listado con KPI por estado, formulario, ficha e impresión A4.
using System.Globalization;
using AdmFralsetech.Application.Commercial;
using AdmFralsetech.Application.Maintenance;
using AdmFralsetech.Web.ViewModels.Shared;

namespace AdmFralsetech.Web.ViewModels.Commercial;

public static class Display
{
    private static readonly CultureInfo Peru = CultureInfo.GetCultureInfo("es-PE");
    public static string Money(decimal value) => value.ToString("N2", Peru);
    public static string Money(string symbol, decimal value) => symbol + " " + value.ToString("N2", Peru);
    public static string Quantity(decimal value) => value.ToString("#,0.####", Peru);
    public static string Date(DateOnly date) => date.ToString("dd/MM/yyyy", Peru);
    public static string Date(DateOnly? date) => date?.ToString("dd/MM/yyyy", Peru) ?? "—";
    public static string Plain(decimal value, int decimals = 2) => Numbers.Plain(value, decimals);
    public static string Percent(decimal value) => (value * 100).ToString("0.##", Peru) + " %";
}

public sealed class QuotationListModel
{
    public GridModel Grid { get; init; } = new();
    public IReadOnlyList<StateKpi> Kpis { get; init; } = [];
    public string Search { get; init; } = "";
    public string State { get; init; } = "";
    public bool CanCreate { get; init; }
    public bool CanPrint { get; init; }
}

public sealed class QuotationFormModel
{
    public QuotationForm Input { get; init; } = new();
    public string? Title { get; init; }
    public string? Numero { get; init; }
    public decimal Rate { get; init; }
    public decimal? ExchangeRate { get; init; }
    public IReadOnlyDictionary<string, IReadOnlyList<CatalogOption>> Catalogs { get; init; } = new Dictionary<string, IReadOnlyList<CatalogOption>>();
    public IReadOnlyList<string> Errors { get; init; } = [];
    public IReadOnlyList<CatalogOption> Catalog(string name) => Catalogs.GetValueOrDefault(name) ?? [];
}

public sealed class QuotationDetailModel
{
    public QuotationRecord Record { get; init; } = new();
    public bool CanEdit { get; init; }
    public bool CanChangeState { get; init; }
    public bool CanPrint { get; init; }
    public bool CanInvoice { get; init; }
    public bool CanCreate { get; init; }
}

public sealed class QuotationPrintModel
{
    public QuotationRecord Record { get; init; } = new();
    public CommercialParameters Company { get; init; } = new();
    public bool HasSignature { get; init; }
    public string Letters => AmountInWords.Write(Record.Total, Record.MonedaLetras);
    public IEnumerable<IGrouping<string, QuotationItemRecord>> Groups => Record.Items.Where(item => !item.Opcional).GroupBy(item => item.Seccion ?? "");
    public IReadOnlyList<QuotationItemRecord> Optional => Record.Items.Where(item => item.Opcional).ToList();
}

public sealed class InvoiceListModel
{
    public GridModel Grid { get; init; } = new();
    public IReadOnlyList<StateKpi> Kpis { get; init; } = [];
    public string Search { get; init; } = "";
    public string Type { get; init; } = "";
    public string State { get; init; } = "";
    public DateOnly? From { get; init; }
    public DateOnly? To { get; init; }
    public bool CanCreate { get; init; }
    public bool CanPrint { get; init; }
}

public sealed class InvoiceFormModel
{
    public InvoiceForm Input { get; init; } = new();
    public CommercialParameters Company { get; init; } = new();
    public decimal Rate { get; init; }
    public IReadOnlyList<string> Errors { get; init; } = [];
    public IReadOnlyList<InvoiceReference> References { get; init; } = [];
    public IReadOnlyDictionary<string, IReadOnlyList<CatalogOption>> Catalogs { get; init; } = new Dictionary<string, IReadOnlyList<CatalogOption>>();
    public IReadOnlyList<CatalogOption> Catalog(string name) => Catalogs.GetValueOrDefault(name) ?? [];
    public string Title => (Input.Id.HasValue ? "Editar " : "Nueva ") + InvoiceTypes.Label(Input.TipoComprobante).ToLowerInvariant();
}

public sealed class InvoiceDetailModel
{
    public InvoiceRecord Record { get; init; } = new();
    public bool CanEdit { get; init; }
    public bool CanEmit { get; init; }
    public bool CanVoid { get; init; }
    public bool CanPrint { get; init; }
    public bool CanCreate { get; init; }
    public bool ElectronicReady { get; init; }
}

public sealed class InvoicePrintModel
{
    public InvoiceRecord Record { get; init; } = new();
    public CommercialParameters Company { get; init; } = new();

    /// <summary>Contenido del QR según SUNAT: RUC|TIPO|SERIE|NÚMERO|IGV|TOTAL|FECHA|TIPO DOC|NÚMERO DOC|HASH|</summary>
    public string QrText => string.Join("|", Company.Ruc, Record.TipoComprobante, Record.Serie, Record.Numero?.ToString(CultureInfo.InvariantCulture) ?? "",
        Numbers.Plain(Record.Igv), Numbers.Plain(Record.Total), Record.FechaEmision.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
        Record.ClienteTipoDocumento, Record.ClienteNumeroDocumento, Record.HashFirma ?? "") + "|";

    public string QrDataUri
    {
        get
        {
            using var generator = new QRCoder.QRCodeGenerator();
            using var data = generator.CreateQrCode(QrText, QRCoder.QRCodeGenerator.ECCLevel.Q);
            var png = new QRCoder.PngByteQRCode(data).GetGraphic(6);
            return "data:image/png;base64," + Convert.ToBase64String(png);
        }
    }
    public string Title => Record.TipoComprobante switch { "01" => "Factura electrónica", "03" => "Boleta de venta electrónica", _ => "Nota de crédito electrónica" };
}
