// Firma: FRANCO LARA | Create date: 12/12/2026 | Muestra el FICO opcional en el selector y conserva el nombre simple al filtrar los cuadros.
using System.Globalization;
using System.Security.Claims;
using GestionServicios.Application.Maintenance;
using GestionServicios.Web.Security;
using GestionServicios.Web.ViewModels.Shared;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;

namespace GestionServicios.Web.Controllers;

[Authorize]
[Route("FiltrosExpediente")]
public sealed class CustomerStoreFiltersController(ICustomerStoreFilters filters) : Controller
{
    [HttpGet("Opciones")]
    [ResponseCache(NoStore = true, Location = ResponseCacheLocation.None)]
    public async Task<IActionResult> Options(long? clientId, string? search, int page = 1, CancellationToken ct = default, bool showFico = true)
    {
        if (!User.HasClaim(AccessService.PermissionClaim, "PRESUPUESTOS.CONSULTAR")
            && !User.HasClaim(AccessService.PermissionClaim, "OC_CLIENTE.CONSULTAR")
            && !User.HasClaim(AccessService.PermissionClaim, "GUIAS.CONSULTAR")) return Forbid();
        if (!ModelState.IsValid || clientId is <= 0 || search?.Length > 200 || page is < 1 or > 100000000)
            return BadRequest();

        try
        {
            var options = await filters.ListAsync(User.FindFirstValue(ClaimTypes.NameIdentifier)!, clientId, search, page, ct);
            return Json(new
            {
                Rows = options.Rows.Select(row => new { Id = row.Id.ToString(CultureInfo.InvariantCulture), row.Code, Name = showFico ? StoreDisplay.Label(row.Name, row.Fico) : row.Name }),
                options.Total,
                options.Page
            });
        }
        catch (MaintenanceException error) { return Conflict(error.Message); }
    }
}
