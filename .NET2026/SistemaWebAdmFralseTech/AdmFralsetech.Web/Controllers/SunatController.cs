// Firma: FRANCO LARA - 05/12/2026 | Envíos a SUNAT: bandeja de pendientes, envío y reintento masivo, resumen diario de boletas, comunicaciones de baja, consulta de tickets y descargas.
using System.Security.Claims;
using AdmFralsetech.Application.Commercial;
using AdmFralsetech.Web.Security;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;

namespace AdmFralsetech.Web.Controllers;

[Authorize(Policy = "perm:COMPROBANTES.CONSULTAR")]
[Route("Facturacion/Sunat")]
public sealed class SunatController(ISunatRepository sunat, IInvoiceRepository invoices, IElectronicInvoicing electronic,
    AdmFralsetech.Infrastructure.Sunat.SunatOptions options, ICommercialParametersRepository parameters, ILogger<SunatController> logger) : Controller
{
    private string Actor => User.FindFirstValue(ClaimTypes.NameIdentifier)!;
    private static DateOnly Today => DateOnly.FromDateTime(TimeZoneInfo.ConvertTime(DateTimeOffset.UtcNow, TimeZoneInfo.FindSystemTimeZoneById("America/Lima")).DateTime);

    [HttpGet("")]
    public async Task<IActionResult> Index(CancellationToken ct)
    {
        var inbox = await sunat.InboxAsync(Actor, ct);
        var company = await parameters.GetAsync(Actor, Today, ct);
        ViewData["Environment"] = company.AmbienteSunat;
        ViewData["Configured"] = electronic.Configured;
        ViewData["SolConfigured"] = !string.IsNullOrWhiteSpace(options.SolUser) && !string.IsNullOrWhiteSpace(options.SolPassword);
        ViewData["CanEmit"] = User.HasClaim(AccessService.PermissionClaim, "COMPROBANTES.EMITIR");
        ViewData["Ruc"] = company.Ruc;
        ViewData["Account"] = company.CuentaDetraccion;
        return View(inbox);
    }

    [HttpPost("EnviarPendientes")]
    [ValidateAntiForgeryToken]
    [Authorize(Policy = "perm:COMPROBANTES.EMITIR")]
    public async Task<IActionResult> SendPending(CancellationToken ct)
    {
        var inbox = await sunat.InboxAsync(Actor, ct);
        int sent = 0, failed = 0, checkedTickets = 0;
        foreach (var invoice in inbox.Pending.Where(item => !item.ViaResumen && item.Estado == "EMITIDO" && item.EstadoSunat is null or "PENDIENTE" or "ERROR").Take(50))
        {
            try { await electronic.SendInvoiceAsync(Actor, invoice.Id, ct); sent++; }
            catch (CommercialException error) { failed++; logger.LogWarning("Envío SUNAT {Id}: {Message}", invoice.Id, error.Message); }
        }
        foreach (var summary in inbox.Summaries.Where(item => item.Estado == "ENVIADO" && item.Ticket is not null))
        {
            try { await electronic.CheckSummaryAsync(Actor, summary.Id, ct); checkedTickets++; }
            catch (CommercialException) { failed++; }
        }
        TempData["Notice"] = $"Procesados {sent} comprobantes y {checkedTickets} tickets." + (failed > 0 ? $" {failed} no se pudieron procesar; revisa su detalle." : "");
        return RedirectToAction(nameof(Index));
    }

    [HttpPost("Resumen")]
    [ValidateAntiForgeryToken]
    [Authorize(Policy = "perm:COMPROBANTES.EMITIR")]
    public async Task<IActionResult> Summary(DateOnly? date, bool send, CancellationToken ct)
    {
        if (date is null) { TempData["Error"] = "Indica la fecha de emisión de las boletas."; return RedirectToAction(nameof(Index)); }
        try
        {
            var id = await sunat.GenerateSummaryAsync(Actor, date.Value, ct);
            TempData["Notice"] = "Resumen diario generado." + (send ? " " + await electronic.SendSummaryAsync(Actor, id, ct) : "");
        }
        catch (CommercialException error) { TempData["Error"] = error.Message; }
        return RedirectToAction(nameof(Index));
    }

    [HttpPost("Resumen/{id:long}/Enviar")]
    [ValidateAntiForgeryToken]
    [Authorize(Policy = "perm:COMPROBANTES.EMITIR")]
    public async Task<IActionResult> SendSummary(long id, CancellationToken ct)
    {
        try { TempData["Notice"] = await electronic.SendSummaryAsync(Actor, id, ct); }
        catch (CommercialException error) { TempData["Error"] = error.Message; }
        return RedirectToAction(nameof(Index));
    }

    [HttpPost("Resumen/{id:long}/Consultar")]
    [ValidateAntiForgeryToken]
    [Authorize(Policy = "perm:COMPROBANTES.EMITIR")]
    public async Task<IActionResult> CheckSummary(long id, CancellationToken ct)
    {
        try { TempData["Notice"] = await electronic.CheckSummaryAsync(Actor, id, ct); }
        catch (CommercialException error) { TempData["Error"] = error.Message; }
        return RedirectToAction(nameof(Index));
    }

    [HttpGet("Resumen/{id:long}/Xml")]
    public async Task<IActionResult> SummaryXml(long id, CancellationToken ct)
        => await invoices.FilesAsync(Actor, null, id, ct) is { Xml: { } xml } files
            ? File(new System.Text.UTF8Encoding(false).GetBytes(xml), "application/xml", files.NombreArchivo + ".xml") : NotFound();

    [HttpGet("Resumen/{id:long}/Cdr")]
    public async Task<IActionResult> SummaryCdr(long id, CancellationToken ct)
        => await invoices.FilesAsync(Actor, null, id, ct) is { Cdr: { } cdr } files ? File(cdr, "application/zip", "R-" + files.NombreArchivo + ".zip") : NotFound();
}
