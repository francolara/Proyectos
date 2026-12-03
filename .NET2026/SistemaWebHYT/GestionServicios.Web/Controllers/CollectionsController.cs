using System.Security.Claims;
using System.Text.Json;
using GestionServicios.Application.Billing;
using GestionServicios.Application.Maintenance;
using GestionServicios.Web.Security;
using GestionServicios.Web.ViewModels.Billing;
using GestionServicios.Web.ViewModels.Reporting;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;

namespace GestionServicios.Web.Controllers;

// Firma: FRANCO LARA | Create date: 02/12/2026 | Lista facturas y registra cobros individuales y masivos.
[Authorize(Policy = "perm:COBRANZA.CONSULTAR")]
[Route("Administracion/Cobranza")]
public sealed class CollectionsController(ICollectionRepository repository, TimeProvider clock) : Controller
{
    private string Actor => User.FindFirstValue(ClaimTypes.NameIdentifier)!;
    private bool CanEdit => User.HasClaim(AccessService.PermissionClaim, "COBRANZA.EDITAR");
    private DateOnly Today => DateOnly.FromDateTime(TimeZoneInfo.ConvertTime(clock.GetUtcNow(),
        TimeZoneInfo.FindSystemTimeZoneById("America/Lima")).DateTime);

    [HttpGet("")]
    public async Task<IActionResult> Index(DateOnly? desde, DateOnly? hasta, string? buscar, string? estado, string? medio,
        int pagina = 1, bool print = false, CancellationToken ct = default)
    {
        var filter = new CollectionFilter(desde, hasta, Blank(buscar), Blank(estado), Blank(medio), pagina);
        if (!ModelState.IsValid || desde > hasta || pagina is < 1 or > 100000 || filter.Search?.Length > 150 ||
            (filter.Status is not null && !CollectionPage.Statuses.Contains(filter.Status)) ||
            (filter.Method is not (null or "FACTORING") && !CollectionPage.DirectMethods.Contains(filter.Method)))
            return BadRequest("Revisa los filtros de cobranza.");

        if (!print) return View(new CollectionList(filter, await repository.ReadCollectionsAsync(Actor, filter, ct), CanEdit));
        if (!User.HasClaim(AccessService.PermissionClaim, "REPORTES.IMPRIMIR")) return Forbid();
        try
        {
            var rows = await ListingReport.AllAsync(async page =>
            {
                var data = await repository.ReadCollectionsAsync(Actor, filter with { Page = page }, ct);
                return (Rows(data), data.GetProperty("Total").GetInt64());
            }, InvoiceId);
            return View("ListingReport", new ListingReport("Cobranza", [
                ListingReport.Range(desde, hasta), ListingReport.Filter("Cliente o factura", filter.Search),
                ListingReport.Filter("Estado", filter.Status is null ? null : CollectionPage.Status(filter.Status)),
                ListingReport.Filter("Medio", filter.Method is null ? null : CollectionPage.Method(filter.Method))], rows.Count,
                new ListingTable(null, ["Factura", "Cliente", "Emisión", "Vencimiento", "Moneda", "Importe", "Cobrado", "Saldo", "Estado", "Medio de pago", "Factoring"],
                    rows.Select(row => new[] { Text(row,"Factura"), Text(row,"Cliente"), ListingReport.Date(row,"Fecha"),
                        ListingReport.Date(row,"FechaVencimiento"), Text(row,"Moneda"), Money(row,"Importe"),
                        Money(row,"Cobrado"), Money(row,"Saldo"), CollectionPage.Status(Text(row,"Estado")),
                        CollectionPage.Method(Text(row,"Medio")),
                        Text(row,"EstadoFactoring") is { Length: > 0 } state ? CommercialPage.FactoringStatus(state) : "—" }))));
        }
        catch (MaintenanceException error) { return Conflict(error.Message); }
    }

    [HttpGet("{id:long}")]
    public async Task<IActionResult> Details(long id, CancellationToken ct)
    {
        if (id <= 0) return NotFound();
        var data = await repository.ReadCollectionsAsync(Actor, new(), ct, invoiceId: id);
        if (Rows(data).Count == 0) return NotFound();
        ViewData["CanEdit"] = CanEdit;
        return View(data);
    }

    [HttpGet("Operacion/{id:long}")]
    public async Task<IActionResult> Operation(long id, CancellationToken ct)
    {
        if (id <= 0) return NotFound();
        var data = await repository.ReadCollectionsAsync(Actor, new(), ct, operationId: id);
        if (!data.TryGetProperty("Operacion", out var operation) || operation.ValueKind != JsonValueKind.Object)
            return NotFound();
        return View(operation);
    }

    [HttpGet("Registrar")]
    [Authorize(Policy = "perm:COBRANZA.EDITAR")]
    public async Task<IActionResult> New(long[] facturas, CancellationToken ct)
    {
        if (!ModelState.IsValid || !ValidSelection(facturas))
        {
            TempData["CollectionError"] = "Selecciona al menos una factura pendiente.";
            return RedirectToAction(nameof(Index));
        }

        var invoices = Rows(await repository.ReadCollectionsAsync(Actor, new(), ct, selection: facturas));
        if (!Collectible(invoices, facturas.Length))
        {
            TempData["CollectionError"] = "Selecciona facturas pendientes del mismo cliente y moneda, disponibles para cobro directo.";
            return RedirectToAction(nameof(Index));
        }
        var input = new CollectionInput
        {
            OperationId = Guid.NewGuid(),
            Date = Today,
            Rows = invoices.Select(row => new CollectionRowInput { InvoiceId = InvoiceId(row), Amount = ListingReport.Amount(row,"Saldo") }).ToList()
        };
        return View(new CollectionForm(input, invoices, Today));
    }

    [HttpPost("Guardar")]
    [Authorize(Policy = "perm:COBRANZA.EDITAR")]
    public async Task<IActionResult> Save(CollectionInput input, CancellationToken ct)
    {
        var selection = input.Rows.Select(row => row.InvoiceId).ToArray();
        if (!ValidSelection(selection)) return BadRequest("Revisa la selección de facturas.");
        input.Reference = Blank(input.Reference);
        if (input.OperationId == Guid.Empty || input.Date is null || input.Date > Today ||
            !CollectionPage.DirectMethods.Contains(input.Method) || input.Reference is not { Length: <= 100 })
            ModelState.AddModelError("", "Completa la fecha, el medio de pago y el número de operación.");
        if (input.Rows.Any(row => row.Amount is not decimal value || value <= 0 || decimal.Round(value, 2) != value))
            ModelState.AddModelError("", "Cada importe debe ser positivo y tener hasta dos decimales.");
        if (ModelState.IsValid)
        {
            try
            {
                var operation = new CollectionOperation(input.OperationId, input.Date!.Value, input.Method!, input.Reference!,
                    input.Rows.Select(row => new CollectionApplication(row.InvoiceId, row.Amount!.Value)).ToArray());
                var id = await repository.SaveCollectionAsync(Actor, operation, ct);
                TempData["CollectionNotice"] = $"Cobro {id} registrado en {selection.Length} factura(s).";
                return selection.Length == 1
                    ? RedirectToAction(nameof(Details), new { id = selection[0] })
                    : RedirectToAction(nameof(Operation), new { id });
            }
            catch (MaintenanceException error) { ModelState.AddModelError("", error.Message); }
        }
        var invoices = Rows(await repository.ReadCollectionsAsync(Actor, new(), ct, selection: selection));
        if (!Collectible(invoices, selection.Length))
        {
            TempData["CollectionError"] = "La selección cambió. Revisa los saldos y vuelve a seleccionar las facturas.";
            return RedirectToAction(nameof(Index));
        }
        return View("New", new CollectionForm(input, invoices, Today));
    }

    private static bool ValidSelection(long[] ids) => ids.Length is >= 1 and <= 100 &&
        ids.All(id => id > 0) && ids.Distinct().Count() == ids.Length;

    private static bool Collectible(IReadOnlyList<JsonElement> invoices, int expected) => invoices.Count == expected &&
        invoices.All(row => row.GetProperty("PuedeCobrar").GetBoolean()) &&
        invoices.Select(row => (row.GetProperty("ClienteId").GetInt64(), Text(row,"Moneda"))).Distinct().Count() == 1;

    private static IReadOnlyList<JsonElement> Rows(JsonElement data) => data.GetProperty("Facturas").EnumerateArray().ToArray();
    private static long InvoiceId(JsonElement row) => row.GetProperty("ComprobanteId").GetInt64();
    private static string Text(JsonElement row, string key) => ListingReport.Text(row,key);
    private static string Money(JsonElement row, string key) => ListingReport.Money(ListingReport.Amount(row,key));
    private static string? Blank(string? value) => string.IsNullOrWhiteSpace(value) ? null : value.Trim();
}
