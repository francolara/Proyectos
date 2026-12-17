// Firma: FRANCO LARA | Create date: 12/12/2026 | Unifica el nombre de tienda con FICO en los documentos impresos y en Excel.
// Firma: FRANCO LARA - 06/11/2026 | Formato conforme al PDF, firma R2, subtítulo configurable y posición como código interno de material. Cabecera y cuadros ampliados; descripción del trabajo solo interna. Ancho transferido de Tienda a Centro SAP FICO. Arial y separación roja del subtítulo. Formato anterior adaptado al Excel con valores netos, sin filas IGV/total final y tienda descriptiva y contacto activo de tienda como Coordinador/Encargado.
// Firma: FRANCO LARA | Create date: 10/12/2026 | Une FICO y tienda con un espacio y usa el código inicial de tienda en los títulos de impresión y Excel. Agrega PPTO a todos los nombres, conserva PS para emergencias y comparte la regla de tienda con el envío para confirmación.
using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;
using GestionServicios.Application.Budgets;
using GestionServicios.Application.Maintenance;
using GestionServicios.Web.ViewModels.Shared;
namespace GestionServicios.Web.ViewModels.Budgets;

public sealed record BudgetPrintGroup(string Name,IReadOnlyList<JsonElement> Lines);
public sealed class BudgetPrintModel
{
    public const string Version="HYT-2026.13";
    public required BudgetRecord Record {get;init;}
    public required string Format {get;init;}
    public required JsonElement Company {get;init;}
    public required string Logo {get;init;}
    public required string Css {get;init;}
    public required DateTimeOffset GeneratedAt {get;init;}
    public JsonElement Revision=>Record.Revision;
    public string Text(string name)=>BudgetRecord.Text(Revision,name);
    public string CompanyText(string name)=>BudgetRecord.Text(Company,name);

    public string ClientAddress
    {
        get
        {
            var address = Text("ClienteDireccion").Trim();
            // La revisión conserva la dirección seguida de departamento, provincia y distrito.
            var parts = address.Split(" / ");
            if (parts.Length < 4 || parts[^3..].Any(string.IsNullOrWhiteSpace))
                return address;

            var district = parts[^1].Trim();
            var street = string.Join(" / ", parts[..^3]).Trim();
            var comma = street.LastIndexOf(',');
            if (comma >= 0)
            {
                var locality = street[(comma + 1)..].Trim().TrimEnd('.');
                if (parts[^3..].Contains(locality, StringComparer.OrdinalIgnoreCase))
                    street = street[..comma].TrimEnd();
            }

            var culture = CultureInfo.GetCultureInfo("es-PE");
            district = district[..1].ToUpper(culture) + district[1..].ToLower(culture);
            return $"{street} - {district.TrimEnd('.')}.";
        }
    }
    public string Subtitle {get;set;}="";
    public string? Signature {get;set;}
    public string State=>Text("Estado");
    public bool IncludesTax=>Text("CodigoTipoIGV")=="CON_IGV";
    public string PriceTax=>IncludesTax?"CON IGV":"SIN IGV";
    public string Currency=>Text("CodigoMoneda");
    public string Symbol=>Text("SimboloMoneda");
    public string CurrencyLabel=>Symbol+" "+Currency;
    public string DetailHeading(string groupName, bool firstGroup) =>
        firstGroup ? string.Join("\n", new[] { Text("DescripcionTrabajo"), groupName }
            .Where(text => !string.IsNullOrWhiteSpace(text))) : groupName;

    public string Number => FormatNumber(Record, " ");

    private static string FormatNumber(BudgetRecord record, string separator) =>
        FormatNumber(record.Text("NumeroInterno"), separator);

    public static string FormatNumber(string number, string separator) =>
        Regex.Replace(number.Trim(), @"^(PS|PPTO)[ -]+0*(?=[0-9]+$)", "$1" + separator);

    public string StoreLabel
    {
        get
        {
            var name = Text("TiendaNombre");
            return StoreDisplay.Label(string.IsNullOrWhiteSpace(name) ? Text("TiendaCodigo") : name,
                Record.Text("TiendaCentroSAPFICO"));
        }
    }

    public static string Title(BudgetRecord record)
    {
        var storeName = BudgetRecord.Text(record.Revision, "TiendaNombre").Trim();
        var store = string.Join(" ", new[] { record.Text("TiendaCentroSAPFICO").Trim(), StoreCodeOrName(storeName) }
            .Where(part => !string.IsNullOrWhiteSpace(part)));
        var number = FormatNumber(record, "");
        var reference = Regex.Replace(number, @"^PPTO[ -]*(?=[0-9])", "");
        var budgetName = reference.Length == 0 ? "" : $"PPTO {reference}";
        var title = string.Join(" - ", new[] { "H Y T", budgetName, store }
            .Where(part => !string.IsNullOrWhiteSpace(part)));
        return SafeFileName(title);
    }

    internal static string StoreCodeOrName(string storeName)
    {
        storeName = storeName.Trim();
        var storeCode = Regex.Match(storeName, @"^(?:[0-9]{3,4}|[A-Za-z][0-9]{2,3})(?=[\s-])");
        return storeCode.Success ? storeCode.Value : storeName;
    }

    internal static string SafeFileName(string title)
    {
        const string invalid = @"<>:""/\|?*";
        return string.Concat(title.Select(character =>
            char.IsControl(character) || invalid.Contains(character) ? '_' : character)).Trim().TrimEnd('.');
    }

    public static string Value(JsonElement source,string name)=>BudgetRecord.Text(source,name);
    public static string Money(decimal? value)=>value.HasValue?value.Value.ToString("N2",CultureInfo.GetCultureInfo("es-PE")):"Pendiente";
    public static decimal? Amount(JsonElement source,string name)=>source.TryGetProperty(name,out var value)&&value.ValueKind==JsonValueKind.Number?value.GetDecimal():null;
    public static string Date(string? value)=>DateOnly.TryParseExact(value,"yyyy-MM-dd",CultureInfo.InvariantCulture,DateTimeStyles.None,out var date)?date.ToString("dd/MM/yyyy"):"—";
    public string Total(string field)=>Money(Amount(Revision,field));
    public decimal? LineAmount(JsonElement line)=>Amount(line,IncludesTax?"Total":"BaseImponible");
    public IReadOnlyList<BudgetPrintGroup> Groups=>Record.Data.GetProperty("Partidas").EnumerateArray().GroupBy(line=>Value(line,"Grupo")).Select(group=>new BudgetPrintGroup(group.Key,group.ToArray())).ToArray();
    public decimal? GroupAmount(BudgetPrintGroup group)=>group.Lines.Any(line=>!LineAmount(line).HasValue)?null:group.Lines.Sum(line=>LineAmount(line)!.Value);
    public decimal? NetUnitPrice(JsonElement line)
    {
        var price=Amount(line,"PrecioUnitario");
        return price.HasValue&&IncludesTax?BudgetAmounts.Round(price.Value/(1+Amount(Revision,"TasaIGVAplicada")!.Value)):price;
    }
    public decimal? NetGroupAmount(BudgetPrintGroup group)=>group.Lines.Any(line=>!Amount(line,"BaseImponible").HasValue)?null:group.Lines.Sum(line=>Amount(line,"BaseImponible")!.Value);
    public static BudgetPrintModel Create(BudgetRecord record,string format,string logo,string css,DateTimeOffset timestamp)
    {
        var snapshot=BudgetRecord.Text(record.Revision,"EmpresaSnapshotJson");
        if(string.IsNullOrWhiteSpace(snapshot))throw new MaintenanceException("Completa los datos de HYT y vuelve a guardar el borrador antes de generar el documento.");
        var company=JsonSerializer.Deserialize<JsonElement>(snapshot);
        if(company.ValueKind!=JsonValueKind.Object||string.IsNullOrEmpty(BudgetRecord.Text(company,"Ruc"))||string.IsNullOrEmpty(BudgetRecord.Text(company,"RazonSocial")))
            throw new MaintenanceException("Los datos corporativos conservados en esta revisión están incompletos.");
        if(format is not ("ANTERIOR" or "NUEVO"))throw new ArgumentException("Formato no válido.");
        return new(){Record=record,Format=format,Company=company,Logo=logo,Css=css,GeneratedAt=timestamp};
    }
}
