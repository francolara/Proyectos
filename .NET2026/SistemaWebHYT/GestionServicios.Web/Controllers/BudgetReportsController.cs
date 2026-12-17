// Firma: FRANCO LARA | Create date: 17/12/2026 | Genera el formato al momento, sin guardar copias ni publicar un historial.
// Firma: FRANCO LARA | Create date: 10/12/2026 | Habilita el selector de destino y devuelve el error de exportación al solicitante.
using System.Security.Claims;
using GestionServicios.Application.Budgets;
using GestionServicios.Application.Maintenance;
using GestionServicios.Web.Services;
using GestionServicios.Web.ViewModels.Budgets;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
namespace GestionServicios.Web.Controllers;

// Firma: FRANCO LARA - 03/11/2026 | Generación y recuperación de impresiones HTML autorizadas y conservadas.
[Authorize(Policy="perm:PRESUPUESTOS.CONSULTAR")]
[Authorize(Policy="perm:REPORTES.CONSULTAR")]
[Route("Presupuestos/Impresiones")]
public sealed class BudgetReportsController(IBudgetRepository budgets,BudgetPrintRenderer renderer,BudgetExcelExporter excel):Controller
{
    private string Actor=>User.FindFirstValue(ClaimTypes.NameIdentifier)!;
    [HttpPost("Generar"), Authorize(Policy = "perm:PRESUPUESTOS.IMPRIMIR")]
    [ResponseCache(NoStore = true, Location = ResponseCacheLocation.None)]
    public async Task<IActionResult> Generate(long budgetId,long revisionId,string format,string? version,CancellationToken ct)
    {
        if(budgetId<=0||revisionId<=0||format is not ("ANTERIOR" or "NUEVO"))return BadRequest("Formato no válido.");
        byte[] expected;try{expected=Convert.FromBase64String(version??"");}catch(FormatException){return BadRequest("Vuelve a abrir la revisión.");}
        if(expected.Length!=8)return BadRequest("Vuelve a abrir la revisión.");
        var record=await budgets.GetAsync(Actor,budgetId,revisionId,1,ct);if(record is null)return NotFound();
        if(!Convert.FromBase64String(BudgetRecord.Text(record.Revision,"VersionFila")).AsSpan().SequenceEqual(expected))return Conflict("La revisión cambió. Vuelve a consultarla.");
        if (!record.AllowsPrint(format)) return BadRequest("La revisión solo admite el formato guardado.");
        try
        {
            var html=await renderer.RenderAsync(ControllerContext,record,format,ct);
            await budgets.RegisterPrintAsync(Actor, revisionId, expected, format, BudgetPrintModel.Version, ct);
            return PrintView(html);
        }
        catch(MaintenanceException error){TempData["Notice"]=error.Message;return RedirectToAction("Details","Budget",new {id=budgetId,revisionId});}
    }
    [HttpPost("Excel"), Authorize(Policy = "perm:PRESUPUESTOS.DESCARGAR")]
    [ResponseCache(NoStore = true, Location = ResponseCacheLocation.None)]
    public async Task<IActionResult> ExportExcel(long budgetId, long revisionId, string? version, CancellationToken ct)
    {
        if (budgetId <= 0 || revisionId <= 0) return BadRequest();
        var expected = new byte[8];
        if (!Convert.TryFromBase64String(version ?? "", expected, out var written) || written != expected.Length)
            return BadRequest("Vuelve a abrir la revisión.");
        var record = await budgets.GetAsync(Actor, budgetId, revisionId, 1, ct);
        if (record is null) return NotFound();
        if (!Convert.FromBase64String(BudgetRecord.Text(record.Revision, "VersionFila")).AsSpan().SequenceEqual(expected))
            return Conflict("La revisión cambió. Vuelve a consultarla.");
        if (!record.AllowsExcel) return BadRequest("La exportación a Excel está disponible para el formato Nuevo.");
        try
        {
            return File(await excel.ExportAsync(record, ct),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                $"{BudgetPrintModel.Title(record)}.xlsx");
        }
        catch (MaintenanceException error)
        {
            if (Request.Headers["X-Hyt-Save"] == "1") return Conflict(error.Message);
            TempData["Notice"] = error.Message;
            return RedirectToAction("Details", "Budget", new { id = budgetId, revisionId });
        }
    }

    private ContentResult PrintView(string html)
    {
        Response.Headers["Content-Security-Policy"]="default-src 'none'; img-src data:; style-src 'unsafe-inline'; script-src 'none'; base-uri 'none'; form-action 'none'; frame-ancestors 'self'";
        Response.Headers["X-Content-Type-Options"]="nosniff";
        // Firma: FRANCO LARA - 10/11/2026 | Barra negra compartida con acciones de impresión y CSV, incluidas impresiones conservadas.
        var bodyStart=html.IndexOf("<body",StringComparison.OrdinalIgnoreCase);
        var toolbarAt=bodyStart<0?-1:html.IndexOf('>',bodyStart);
        if(toolbarAt<0)return Content(html,"text/html; charset=utf-8");

        var saveUrl=System.Text.Encodings.Web.HtmlEncoder.Default.Encode(Url.Content("~/hyt-save-file.js")!);
        var scriptUrl=System.Text.Encodings.Web.HtmlEncoder.Default.Encode(Url.Content("~/hyt-report-actions.js")!);
        var styleUrl=System.Text.Encodings.Web.HtmlEncoder.Default.Encode(Url.Content("~/hyt-report-toolbar.css")!);
        var printOnly = html.AsSpan(bodyStart, toolbarAt - bodyStart)
            .Contains("data-print-only=\"true\"", StringComparison.Ordinal);
        var csvButton = printOnly ? "" : """<button type="button" data-report-csv>Exportar CSV</button>""";
        var toolbar=$"""
            <link rel="stylesheet" href="{styleUrl}" />
            <nav class="hyt-print-toolbar" aria-label="Acciones del presupuesto">
                <button type="button" data-report-print>Imprimir / Guardar PDF</button>
                {csvButton}
            </nav>
            <script src="{saveUrl}" defer></script>
            <script src="{scriptUrl}" defer></script>
            """;
        Response.Headers["Content-Security-Policy"]="default-src 'none'; img-src data:; style-src 'self' 'unsafe-inline'; script-src 'self'; base-uri 'none'; form-action 'none'; frame-ancestors 'self'";
        return Content(html.Insert(toolbarAt+1,toolbar),"text/html; charset=utf-8");
    }
}
