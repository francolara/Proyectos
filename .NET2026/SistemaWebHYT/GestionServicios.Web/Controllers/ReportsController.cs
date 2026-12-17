// Firma: FRANCO LARA | Create date: 10/12/2026 | Aplica el selector de cliente y tienda a consultas e impresiones e incorpora los cuadros de seguimiento y el filtro de OC pendientes de subida en el desplegable de estados.
using GestionServicios.Web.ViewModels.Budgets;
using System.Security.Claims;
using System.Text.Json;
using GestionServicios.Application.Budgets;
using GestionServicios.Application.Reporting;
using GestionServicios.Application.Maintenance;
using GestionServicios.Web.ViewModels.Reporting;
using GestionServicios.Web.Security;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
namespace GestionServicios.Web.Controllers;
// Firma: FRANCO LARA - 03/11/2026 | Reportes HTML paginados por cohorte y moneda, sin emisión fiscal.
// Firma: FRANCO LARA - 05/11/2026 | Conserva filtros del panel y entre páginas.
// Firma: FRANCO LARA - 06/11/2026 | Reportes integrales Presupuesto/OC, estados vigentes, pendientes y exportación HTML de todos los resultados. Rutas Index/Print separadas para que menú y enlaces de consulta nunca resuelvan a impresión.
[Authorize(Policy="perm:REPORTES.CONSULTAR")]
[Route("Reportes")]
public sealed class ReportsController(IReportingRepository repository,TimeProvider clock,ICustomerStoreFilters customerStore):Controller
{
    [HttpGet("")]
    public Task<IActionResult> Index(string? kind=null,DateOnly? from=null,DateOnly? to=null,int page=1,string? search=null,string? state=null,string? type=null,bool pendingGuide=false,bool pendingOrder=false,bool pendingConfirmation=false,bool pendingInvoice=false,CancellationToken ct=default,long? clientId=null,long? storeId=null,bool pendingUpload=false)
        =>Query(kind,from,to,page,search,state,type,pendingGuide,pendingOrder,pendingConfirmation,pendingInvoice,false,ct,clientId,storeId,pendingUpload);
    [HttpGet("Imprimir"), Authorize(Policy = "perm:REPORTES.IMPRIMIR")]
    public Task<IActionResult> Print(string? kind=null,DateOnly? from=null,DateOnly? to=null,int page=1,string? search=null,string? state=null,string? type=null,bool pendingGuide=false,bool pendingOrder=false,bool pendingConfirmation=false,bool pendingInvoice=false,CancellationToken ct=default,long? clientId=null,long? storeId=null,bool pendingUpload=false)
        =>Query(kind,from,to,1,search,state,type,pendingGuide,pendingOrder,pendingConfirmation,pendingInvoice,true,ct,clientId,storeId,pendingUpload);
    [HttpPost("ImprimirCuadroEnvio"), Authorize(Policy = "perm:REPORTES.IMPRIMIR"), ValidateAntiForgeryToken]
    public Task<IActionResult> PrintDispatch(DateOnly? from, DateOnly? to, string? search, string? state, string? type,
        bool pendingGuide, bool pendingOrder, bool pendingConfirmation, bool pendingInvoice, string? excludedIds, CancellationToken ct, string kind = ReportKinds.Dispatch, long? clientId = null, long? storeId = null, bool pendingUpload = false)
    {
        if (!ReportKinds.IsWorksheet(kind)) return Task.FromResult<IActionResult>(BadRequest("Reporte no válido."));
        var excluded = new HashSet<long>();
        foreach (var value in (excludedIds ?? "").Split(',', StringSplitOptions.RemoveEmptyEntries))
        {
            if (!long.TryParse(value, out var id) || id <= 0)
                return Task.FromResult<IActionResult>(BadRequest("Revisa la selección de filas."));
            excluded.Add(id);
        }

        return Query(kind, from, to, 1, search, state, type, pendingGuide, pendingOrder,
            pendingConfirmation, pendingInvoice, true, ct, clientId, storeId, pendingUpload, excluded);
    }

    private async Task<IActionResult> Query(string? kind,DateOnly? from,DateOnly? to,int page,string? search,string? state,string? type,bool pendingGuide,bool pendingOrder,bool pendingConfirmation,bool pendingInvoice,bool print,CancellationToken ct,long? clientId,long? storeId,bool pendingUpload,HashSet<long>? excluded=null)
    {
        kind??=User.HasClaim(AccessService.PermissionClaim,"PRESUPUESTOS.CONSULTAR")?"PRESUPUESTO":"OC_CLIENTE";
        var first=from??ReportingDates.Today(clock).AddMonths(-1);var last=to??ReportingDates.Today(clock);
        if (state == ReportDisplay.PendingUploadState)
            (state, pendingUpload) = (null, true);
        var states=ReportDisplay.States(kind);
        if(!ModelState.IsValid||!ReportKinds.All.ContainsKey(kind)||state is not null&&!states.ContainsKey(state)&&!(kind is ("OC_CLIENTE" or ReportKinds.OrderTracking) && state=="CANCELADA")||type is not (null or "INVITACION" or "EMERGENCIA")||search?.Length>200||page is <1 or >100000000||first>last||last==DateOnly.MaxValue||!ReportKinds.IsBudget(kind)&&pendingOrder)return BadRequest("Revisa reporte, estado, fechas y filtros.");
        if(!User.HasClaim(AccessService.PermissionClaim,ReportKinds.Permission(kind))||pendingInvoice&&!User.HasClaim(AccessService.PermissionClaim,"FACTURADO.CONSULTAR")||pendingConfirmation&&!User.HasClaim(AccessService.PermissionClaim,"CONFIRMACIONES.CONSULTAR")||pendingGuide&&!User.HasClaim(AccessService.PermissionClaim,"GUIAS.CONSULTAR")||(pendingOrder||kind is ReportKinds.PendingOrders or ReportKinds.PendingHes)&&!User.HasClaim(AccessService.PermissionClaim,"OC_CLIENTE.CONSULTAR")
            ||kind==ReportKinds.PendingHes&&!User.HasClaim(AccessService.PermissionClaim,"CONFIRMACIONES.CONSULTAR"))return Forbid();
        if (clientId is <= 0 || storeId is <= 0) return BadRequest("Revisa el cliente y la tienda.");
        if (pendingUpload && !ReportKinds.ShowsPlatformUpload(kind))
            return BadRequest("Este reporte no admite el filtro de subida a plataforma.");
        if (pendingUpload && !User.HasClaim(AccessService.PermissionClaim,"OC_CLIENTE.CONSULTAR")) return Forbid();
        var filters=new ReportFilter(search,state,type,pendingGuide,pendingOrder,pendingConfirmation,pendingInvoice,print,pendingUpload);
        try
        {
            var actor = User.FindFirstValue(ClaimTypes.NameIdentifier)!;
            var selection = await customerStore.ResolveAsync(actor, clientId, storeId, ct);
            if (selection is null) return BadRequest("Selecciona una tienda del cliente indicado.");
            var data = await repository.ReportAsync(actor, kind,
                ReportingDates.Start(first), ReportingDates.Start(last.AddDays(1)), print ? 1 : page, ct, filters: filters, clientId: clientId, storeId: storeId);
            if (excluded is { Count: > 0 })
            {
                var rows = data.Rows.Where(row => !excluded.Contains(row.GetProperty("Id").GetInt64())).ToArray();
                var amounts = rows.GroupBy(row => BudgetRecord.Text(row, "CodigoMoneda"))
                    .OrderBy(group => group.Key, StringComparer.Ordinal)
                    .Select(group =>
                    {
                        var values = group.Select(row => row.GetProperty("Total"))
                            .Where(total => total.ValueKind == JsonValueKind.Number).ToArray();
                        return new ReportAmount(group.Key, values.Length == 0 ? null : values.Sum(total => total.GetDecimal()),
                            group.LongCount());
                    }).ToArray();
                data = data with { Rows = rows, Total = rows.LongLength, Amounts = amounts };
            }
            return View(print ? "Print" : "Index", new ReportModel(kind, first, last, data, Filters: filters, Print: print, CustomerStore: selection));
        }
        catch(MaintenanceException error){return Conflict(error.Message);}
    }
}
