// Firma: FRANCO LARA - 04/12/2026 | Imprime y filtra la referencia junto a la razón social del proveedor.
// Firma: FRANCO LARA - 02/12/2026 | Incluye enlaces separados para visualizar o descargar adjuntos en Reportes de Planillas.
using System.Globalization;
using System.Security.Claims;
using System.Text.Json;
using GestionServicios.Application.Billing;
using GestionServicios.Application.Maintenance;
using GestionServicios.Application.Payroll;
using GestionServicios.Web.Security;
using GestionServicios.Web.ViewModels.Billing;
using GestionServicios.Web.ViewModels.Reporting;
using GestionServicios.Web.ViewModels.Shared;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;

namespace GestionServicios.Web.Controllers;

[Authorize]
[ResponseCache(NoStore = true, Location = ResponseCacheLocation.None)]
public sealed class OperationalReportsController(IPayPlanningRepository planning, IPayrollObligationsRepository obligations,
    ISupplierPaymentsRepository suppliers, ICommercialDocumentRepository documents, TimeProvider clock) : Controller
{
    private string Actor => User.FindFirstValue(ClaimTypes.NameIdentifier)!;
    private bool CanPrint => Has("REPORTES.IMPRIMIR");
    private bool Has(string permission) => User.HasClaim(AccessService.PermissionClaim, permission);

    [HttpGet("/Planillas/Reportes")]
    [Authorize(Policy = "perm:REPORTES_PLANILLAS.CONSULTAR")]
    public async Task<IActionResult> Payroll(OperationalReportFilter filter, bool print, CancellationToken ct)
    {
        var options = new Dictionary<string, string>();
        if (Has("PAGOS_PERSONAL.CONSULTAR"))
        {
            options.Add("PLANILLA", "Planificación de Planilla");
            options.Add("CTS", "CTS");
            options.Add("GRATIF", "Gratificaciones");
        }
        if (Has("OBLIGACIONES.CONSULTAR")) options.Add("PENSIONES", "Pensiones");
        if (options.Count == 0 || print && !CanPrint) return Forbid();

        filter.Kind ??= options.Keys.First();
        if (!options.TryGetValue(filter.Kind, out var title)) return Forbid();
        if (!ModelState.IsValid || !ValidCommon(filter) || filter.Search?.Length > 180 ||
            filter.Regime is not (null or "AFP" or "ONP") || filter.Entity?.Length > 120 ||
            filter.Frequency is not (null or "SEMANAL" or "QUINCENAL" or "MENSUAL"))
            return BadRequest("Revisa los filtros.");

        var today = DateOnly.FromDateTime(TimeZoneInfo.ConvertTime(clock.GetUtcNow(),
            TimeZoneInfo.FindSystemTimeZoneById("America/Lima")).DateTime);
        filter.Month ??= today.ToString("yyyy-MM", CultureInfo.InvariantCulture);
        if (!DateOnly.TryParseExact(filter.Month + "-01", "yyyy-MM-dd", CultureInfo.InvariantCulture,
            DateTimeStyles.None, out var month)) return BadRequest("Selecciona un mes válido.");
        var from = month;
        var to = EndOfMonth(month);
        if (filter.Kind is "CTS" or "GRATIF")
        {
            filter.Year ??= today.Year;
            filter.Period ??= today.Month <= (filter.Kind == "CTS" ? 5 : 6) ? 1 : 2;
            if (filter.Year is < 2 or > 9998 || filter.Period is not (1 or 2)) return BadRequest("Selecciona un semestre válido.");
            var year = filter.Year.Value;
            from = filter.Kind == "CTS"
                ? filter.Period == 1 ? new DateOnly(year - 1, 11, 1) : new DateOnly(year, 5, 1)
                : new DateOnly(year, filter.Period == 1 ? 1 : 7, 1);
            to = from.AddMonths(6).AddDays(-1);
        }

        List<string> summary = [ListingReport.Range(from, to), ListingReport.Filter("Estado", StatusLabel(filter.Status))];
        var attachments = new List<PaymentDocumentLinks[]>();
        ListingReport report;
        string[] entities = [];
        if (filter.Kind == "PENSIONES")
        {
            var data = await obligations.ObligationsAsync(Actor, month, ct);
            var estimates = await obligations.PensionEstimatesAsync(Actor, month, ct, includeWorkers: true);
            entities = estimates.Where(item => item.Regimen == "AFP" && item.Trabajadores is { Length: > 0 }).Select(item => item.Entidad)
                .Concat(data.Obligaciones.Where(row => row.Tipo == "AFP").Select(row => row.Entidad))
                .Distinct(StringComparer.OrdinalIgnoreCase).Order().ToArray();
            var entity = filter.Regime == "ONP" ? null : filter.Entity;
            summary.Add(ListingReport.Filter("Régimen", filter.Regime));
            summary.Add(ListingReport.Filter("Administradora", entity));
            var rows = data.Obligaciones.Where(row => (filter.Regime is null || filter.Regime == row.Tipo)
                && (entity is null || row.Tipo == "AFP" && string.Equals(row.Entidad, entity, StringComparison.OrdinalIgnoreCase))
                && MatchesStatus(filter.Status, row.FechaPago is not null)).ToArray();
            foreach (var row in rows)
                attachments.Add(Files(row.AdjuntosPago, "PayrollObligations", index =>
                    new { id = row.ObligacionId, month = filter.Month, index }));

            var partial = data.Obligaciones.Any(row => row.FechaPago is null) && data.Obligaciones.Any(row => row.FechaPago is not null);
            if (partial) summary.Add(ListingReport.Filter("Estado del período", "Pago parcial"));
            report = new ListingReport(title, summary, rows.Length,
                new(null, ["Correlativo", "Período", "Régimen", "Entidad", "Importe (S/)", "Estado", "Fecha de pago", "N.º de operación", "Observación"],
                    rows.Select(row => new[] { data.PlanId?.ToString("D6") ?? "—", filter.Month, row.Tipo, row.Entidad,
                        ListingReport.Money(row.Importe), row.Estado == "PAGADA" ? "Pagada" : row.Estado == "VENCIDA" ? "Pendiente · Vencida" : "Pendiente",
                        ListingReport.Date(row.FechaPago), row.ReferenciaPago ?? "", row.ObservacionPago ?? "" })),
                PayrollTotals(rows.Select(row => (row.Importe, row.FechaPago is not null))));
        }
        else
        {
            if (filter.Kind == "PLANILLA") summary.Add(ListingReport.Filter("Frecuencia", filter.Frequency));
            summary.Add(ListingReport.Filter("Trabajador", filter.Search));
            var plans = await planning.ReportPlansAsync(Actor, filter.Kind, from, to,
                filter.Kind == "PLANILLA" ? filter.Frequency : null, Clean(filter.Search), ct);
            var rows = plans.Where(row => MatchesStatus(filter.Status, row.FechaPago is not null)).ToArray();
            foreach (var row in rows)
                attachments.Add(Files(row.AdjuntosPago, "PayPlanning", index =>
                    new { frequency = row.Frecuencia, from = row.Desde.ToString("yyyy-MM-dd"), index }));

            report = new ListingReport(title, summary, rows.Length,
                new(null, ["Correlativo", "Período", "Trabajadores", "Importe (S/)", "Estado", "Fecha de pago", "N.º de operación", "Observación"],
                    rows.Select(row => new[] { row.NumeroPlan.ToString("D6"), ListingReport.Range(row.Desde, row.Hasta),
                        row.Trabajadores.ToString(), ListingReport.Money(row.Importe), row.FechaPago.HasValue ? "Pagada" : "Pendiente",
                        ListingReport.Date(row.FechaPago), row.ReferenciaPago ?? "", row.ObservacionPago ?? "" })),
                PayrollTotals(rows.Select(row => (row.Importe, row.FechaPago is not null))));
        }

        return Present("Reportes de Planillas", filter, options, report, attachments, entities, true, print);
    }

    [HttpGet("/Logistica/Reportes")]
    [Authorize(Policy = "perm:PAGOS_PROVEEDOR.CONSULTAR")]
    public async Task<IActionResult> Logistics(OperationalReportFilter filter, bool print, CancellationToken ct)
    {
        if (print && !CanPrint) return Forbid();
        filter.Kind ??= "PROVEEDORES";
        if (!ModelState.IsValid || !ValidCommon(filter) || filter.Kind is not ("PROVEEDORES" or "DETRACCIONES")
            || filter.From > filter.To || filter.To == DateOnly.MaxValue || filter.Supplier?.Length > 150 ||
            filter.Search?.Length > 150 || filter.Currency is not (null or "PEN" or "USD") ||
            filter.SupplierId is <= 0 || filter.BudgetId is <= 0) return BadRequest("Revisa los filtros.");

        var options = new Dictionary<string, string> { ["PROVEEDORES"] = "Pagos a proveedores", ["DETRACCIONES"] = "Pago de detracciones" };
        List<string> summary = [ListingReport.Range(filter.From, filter.To),
            ListingReport.Filter("Proveedor", filter.Supplier ?? filter.SupplierId?.ToString()),
            ListingReport.Filter(filter.Kind == "PROVEEDORES" ? "Presupuesto" : "Comprobante", filter.Search ?? filter.BudgetId?.ToString()),
            ListingReport.Filter("Moneda", filter.Currency), ListingReport.Filter("Estado", StatusLabel(filter.Status))];

        try
        {
            ListingReport report;
            if (filter.Kind == "PROVEEDORES")
            {
                var state = filter.Status switch { "PENDIENTE" => "PENDIENTES", "PAGADA" => "PAGADOS", _ => "TODOS" };
                var criteria = new SupplierCostFilters(filter.From, filter.To, state, Clean(filter.Search));
                var all = await ListingReport.AllAsync(async page =>
                {
                    var loaded = await suppliers.CostsAsync(Actor, filter.BudgetId, filter.SupplierId, null, false, page, ct, criteria);
                    return (loaded, loaded.FirstOrDefault()?.Total ?? 0);
                }, (SupplierCost row) => row.Id);
                var rows = all.Where(row => Matches(row.SupplierDisplayName, filter.Supplier) && Matches(row.BudgetNumber, filter.Search)
                    && (filter.Currency is null || row.Currency == filter.Currency)).ToArray();
                report = new ListingReport(options[filter.Kind], summary, rows.Length,
                    new(null, ["Fecha de registro", "Proveedor", "Presupuesto", "Moneda", "Importe", "Abonos", "Saldo", "Estado"],
                        rows.Select(row => new[] { ListingReport.Date(row.CostDate), row.SupplierDisplayName, row.BudgetNumber, row.Currency,
                            ListingReport.Money(row.Amount), ListingReport.Money(row.Paid), ListingReport.Money(row.Balance),
                            row.Balance <= 0 ? "Pagado" : row.Paid > 0 ? "Pago parcial" : "Pendiente" })),
                    new("Totales por moneda", ["Moneda", "Importe", "Abonos", "Saldo"],
                        rows.GroupBy(row => row.Currency).Select(group => new[] { group.Key, ListingReport.Money(group.Sum(row => row.Amount)),
                            ListingReport.Money(group.Sum(row => row.Paid)), ListingReport.Money(group.Sum(row => row.Balance)) })));
            }
            else
            {
                var all = await ListingReport.AllJsonAsync(page => documents.ReadWithholdingsAsync(Actor,
                    filter.Status ?? "TODOS", Clean(filter.Supplier), Clean(filter.Search), page, ct), "ComprobanteId");
                var rows = all.Where(row => (filter.Currency is null || ListingReport.Text(row, "MonedaDetraccion") == filter.Currency) &&
                    Matches(CommercialPage.Number(row), filter.Search) && MatchesDate(row, filter.From, filter.To)).ToArray();
                report = CommercialListingReport.Withholdings(rows, summary);
            }
            return Present("Reportes logísticos", filter, options, report, [], [], false, print);
        }
        catch (MaintenanceException error) { return Conflict(error.Message); }
    }

    private IActionResult Present(string title, OperationalReportFilter filter, IReadOnlyDictionary<string, string> kinds,
        ListingReport report, IReadOnlyList<PaymentDocumentLinks[]> attachments, string[] entities, bool payroll, bool print) =>
        print ? View("~/Views/Shared/ListingReport.cshtml", report) :
            View("Index", new OperationalReportPage(title, filter, kinds, report, attachments, entities, payroll, CanPrint));

    private static ListingTable PayrollTotals(IEnumerable<(decimal Amount, bool Paid)> rows)
    {
        var values = rows.ToArray();
        return new("Totales", ["Moneda", "Pendiente", "Pagado", "Total"],
            [new[] { "PEN", ListingReport.Money(values.Where(row => !row.Paid).Sum(row => row.Amount)),
                ListingReport.Money(values.Where(row => row.Paid).Sum(row => row.Amount)), ListingReport.Money(values.Sum(row => row.Amount)) }]);
    }

    private static DateOnly EndOfMonth(DateOnly month) => new(month.Year, month.Month, DateTime.DaysInMonth(month.Year, month.Month));
    private static bool ValidCommon(OperationalReportFilter filter) => filter.Status is null or "PENDIENTE" or "PAGADA";
    private static bool MatchesStatus(string? status, bool paid) => status is null || paid == (status == "PAGADA");
    private static string? StatusLabel(string? status) => status switch { "PAGADA" => "Pagados", "PENDIENTE" => "Pendientes", _ => null };
    private static string? Clean(string? value) => string.IsNullOrWhiteSpace(value) ? null : value.Trim();
    private static bool Matches(string value, string? search) => Clean(search) is not { } text ||
        CultureInfo.GetCultureInfo("es-PE").CompareInfo.IndexOf(value, text, CompareOptions.IgnoreCase | CompareOptions.IgnoreNonSpace) >= 0;

    private static bool MatchesDate(JsonElement row, DateOnly? from, DateOnly? to) =>
        from is null && to is null || DateOnly.TryParse(ListingReport.Text(row, "Fecha"), CultureInfo.InvariantCulture,
            DateTimeStyles.None, out var date) && (from is null || date >= from) && (to is null || date <= to);

    private PaymentDocumentLinks[] Files(GestionServicios.Application.Followup.DocumentAttachment[]? documents,
        string controller, Func<int, object> routeValues) =>
        (documents ?? []).Select((document, index) =>
            PaymentDocumentLinks.Create(Url, controller, document.NombreOriginal, routeValues(index))).ToArray();
}

public sealed class OperationalReportFilter
{
    public string? Kind { get; set; }
    public string? Month { get; set; }
    public int? Year { get; set; }
    public int? Period { get; set; }
    public string? Frequency { get; set; }
    public string? Search { get; set; }
    public string? Status { get; set; }
    public string? Regime { get; set; }
    public string? Entity { get; set; }
    public DateOnly? From { get; set; }
    public DateOnly? To { get; set; }
    public string? Supplier { get; set; }
    public string? Currency { get; set; }
    public long? SupplierId { get; set; }
    public long? BudgetId { get; set; }

    public Dictionary<string, string> PrintRoute()
    {
        var values = new Dictionary<string, string> { ["print"] = "true" };
        foreach (var (key, value) in new (string, string?)[]
        {
            ("kind", Kind), ("month", Month), ("year", Year?.ToString()), ("period", Period?.ToString()),
            ("frequency", Frequency), ("search", Search), ("status", Status), ("regime", Regime), ("entity", Entity),
            ("from", From?.ToString("yyyy-MM-dd")), ("to", To?.ToString("yyyy-MM-dd")), ("supplier", Supplier),
            ("currency", Currency), ("supplierId", SupplierId?.ToString()), ("budgetId", BudgetId?.ToString())
        })
            if (!string.IsNullOrWhiteSpace(value)) values.Add(key, value);
        return values;
    }
}

public sealed record OperationalReportPage(string Title, OperationalReportFilter Filter, IReadOnlyDictionary<string, string> Kinds,
    ListingReport Report, IReadOnlyList<PaymentDocumentLinks[]> Attachments, string[] Entities, bool Payroll, bool CanPrint);
