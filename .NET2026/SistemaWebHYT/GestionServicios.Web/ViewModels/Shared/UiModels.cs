// Firma: FRANCO LARA | Create date: 12/12/2026 | Comparte el rótulo de tienda con FICO opcional y conserva el nombre simple en los filtros de los cuadros.
using System.Globalization;
using System.Text.Json;
using GestionServicios.Application.Budgets;
using GestionServicios.Application.Payroll;
using GestionServicios.Contracts;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Routing;
namespace GestionServicios.Web.ViewModels.Shared;

public sealed record PaymentDocumentLinks(string Name, string PreviewUrl, string DownloadUrl)
{
    public static PaymentDocumentLinks Create(IUrlHelper url, string controller, string name, object routeValues)
    {
        var route = new RouteValueDictionary(routeValues) { ["download"] = false };
        var previewUrl = url.Action("PaymentDocument", controller, route)!;
        route["download"] = true;
        return new(name, previewUrl, url.Action("PaymentDocument", controller, route)!);
    }
}

public sealed record PayrollPaymentSummary(string? Entity, DateOnly Date, string? Reference,
    string? Observation, IReadOnlyList<PaymentDocumentLinks> Documents);

public sealed record PayrollPeriodSummary(string Id, string Title, DateOnly From, DateOnly To, long? Number,
    string Status, IReadOnlyList<PayrollPaymentSummary> Payments)
{
    public static PayrollPeriodSummary ForPlan(IUrlHelper url, PayPlan plan)
    {
        var title = plan.Frecuencia switch
        {
            "QUINCENAL" when plan.Desde.Day <= 15 => "Primera quincena",
            "QUINCENAL" => "Segunda quincena",
            "SEMANAL" => "Período semanal",
            "MENSUAL" => "Período mensual",
            _ => "Período semestral"
        };
        var status = plan.FechaPago.HasValue ? "PAGADA" : plan.PlanId.HasValue ? "PENDIENTE" : "SIN GUARDAR";
        PayrollPaymentSummary[] payments = [];
        if (plan.FechaPago is DateOnly paid)
        {
            var from = plan.Desde.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            var documents = (plan.AdjuntosPago ?? []).Select((document, index) => PaymentDocumentLinks.Create(
                url, "PayPlanning", document.NombreOriginal, new { frequency = plan.Frecuencia, from, index })).ToArray();
            payments = [new(null, paid, plan.ReferenciaPago, plan.ObservacionPago, documents)];
        }
        return new("pay-plan", title, plan.Desde, plan.Hasta, plan.NumeroPlan, status, payments);
    }
}

public static class IntegerDisplay
{
    public static string WithThousands(string? value) =>
        int.TryParse(value, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var number)
            ? number.ToString("N0", CultureInfo.InvariantCulture)
            : value ?? string.Empty;
}

public sealed record DatePickerModel(string Name, string Label, DateOnly? Value = null, bool ReadOnly = false, bool Required = false, DateOnly? Min = null, DateOnly? Max = null)
{
    public string Id => "date_" + System.Text.RegularExpressions.Regex.Replace(Name, "[^a-zA-Z0-9_]", "_");
}
public sealed record FilterChoice(string Value,string Label);
public sealed record PayrollCatalogPicker(string Id, string TargetId, string Label,
    IReadOnlyList<GestionServicios.Application.Payroll.PayrollCatalogEntry> Entries, string? RegimeFieldId = null);
public sealed record FilterSelect(string Name,string Label,string Value,IReadOnlyList<FilterChoice> Choices);
public sealed record FilterCheck(string Name,string Label,bool Checked);
public sealed record StateKpi(string Code,string Label,long Count);
public sealed record FilterText(string Name,string Label,string Value);
public static class StoreDisplay
{
    public static string Label(string? name, string? fico, string empty = "")
    {
        name = name?.Trim();
        fico = fico?.Trim();
        if (string.IsNullOrEmpty(name)) return empty;
        if (string.IsNullOrEmpty(fico) || name.Equals(fico, StringComparison.OrdinalIgnoreCase)) return name;
        if (name.StartsWith(fico + " ", StringComparison.OrdinalIgnoreCase))
            name = name[fico.Length..].TrimStart();
        return $"{fico} {name}";
    }

    public static string FromRow(JsonElement row, string empty = "")
    {
        var fico = BudgetRecord.Text(row, "TiendaCentroSAPFICO");
        return Label(BudgetRecord.Text(row, "TiendaNombre"),
            string.IsNullOrWhiteSpace(fico) ? BudgetRecord.Text(row, "Fico") : fico, empty);
    }
}

public sealed record CustomerStoreFilterModel(GestionServicios.Application.Maintenance.CustomerStoreSelection Selection,
    string? ClientText = null, string? StoreText = null, bool ShowFico = true)
{
    public string? ClientLabel => Selection.Client?.Name ?? ClientText;
    public string? StoreLabel => ShowFico && Selection.Store is { } store
        ? StoreDisplay.Label(store.Name, store.Fico) : Selection.Store?.Name ?? StoreText;
}
public sealed class FilterModel
{
    public CustomerStoreFilterModel? CustomerStore { get; init; }
    public IReadOnlyList<FilterCheck> Checks {get;init;}=[];
    public IReadOnlyList<FilterText> Texts {get;init;}=[];
    public IReadOnlyList<FilterSelect> Selects {get;init;}=[];
    public string Search { get; init; } = "";
    public DateOnly? From { get; init; }
    public DateOnly? To { get; init; }
    public bool WithDates { get; init; }
    public string Placeholder { get; init; } = "Código o descripción";
    public string Controller { get; init; } = "Home";
    public string Action { get; init; } = "Index";
    public static FilterModel DocumentDefaults(string controller)
    {
        var today = DateOnly.FromDateTime(TimeZoneInfo.ConvertTime(DateTimeOffset.UtcNow, TimeZoneInfo.FindSystemTimeZoneById("America/Lima")).DateTime);
        return new() { Controller = controller, WithDates = true, From = today.AddMonths(-1), To = today };
    }
}
public sealed record GridAction(string Label,string Url,bool Popup=false,bool HasRecord=false,bool NewTab=false);
public sealed record GridCellAction(string Url,bool DoubleClick=false,string? Label=null,bool Navigate=false,string? CssClass=null);
public sealed record GridRow(string Id, IReadOnlyList<string> Cells, bool CanView = true, bool CanEdit = false,IReadOnlyList<GridAction>? Actions=null,IReadOnlyDictionary<int,GridCellAction>? CellActions=null);
public sealed class GridModel
{
    public string Label { get; init; } = "Resultados";
    public string Controller { get; init; } = "Home";
    public string Action { get; init; } = "Index";
    public string? ConsultEditAction { get; init; }
    public IReadOnlyList<string> Headers { get; init; } = [];
    public IReadOnlyDictionary<int,string>? HeaderPartials { get; init; }
    public IReadOnlyList<GridRow> Rows { get; init; } = [];
    public long TotalRecords { get; init; }
    public int Page { get; init; } = 1;
    public long TotalPages => TotalRecords / 20 + (TotalRecords % 20 == 0 ? 0 : 1);
    public string? Error { get; init; }
    public Dictionary<string,string> Query { get; init; } = [];
    public Dictionary<string,string> RowQuery { get; init; } = [];
    public Dictionary<string,string> QueryFor(int page) => new(Query) { ["page"] = page.ToString(System.Globalization.CultureInfo.InvariantCulture) };
    public Dictionary<string,string> PrintQuery() => new(Query) { ["print"] = "true" };
    public void Validate()
    {
        if (Rows.Count > 20 || Page < 1 || TotalRecords < 0 || Rows.Any(row => row.Cells.Count != Headers.Count))
            throw new ArgumentException("La grilla requiere una página SQL válida de hasta 20 registros y columnas coherentes.");
    }
}
public sealed class RecordFormModel
{
    public string Title { get; init; } = "Registro";
    public string Section { get; init; } = "";
    public string? Id { get; init; }
    public bool ReadOnly { get; init; }
    public bool IsNew { get; init; }
    public string Controller { get; init; } = "Home";
    public string SaveAction { get; init; } = "Save";
    public string? FieldsPartial { get; init; }
    public object? Fields { get; init; }
    public string? Error { get; init; }
    public RecordTrace? Trace { get; init; }
}
public sealed record ModalModel(string Id, string Title, string? Subtitle = null, string? ContentPartial = null, object? Content = null);
public static class PeruDate
{
    public static string Display(DateTimeOffset value) => TimeZoneInfo.ConvertTime(value, TimeZoneInfo.FindSystemTimeZoneById("America/Lima")).ToString("dd/MM/yyyy HH:mm", System.Globalization.CultureInfo.GetCultureInfo("es-PE"));
}
