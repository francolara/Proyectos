using System.Security.Claims;
using AdmFralsetech.Application.Commercial;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
namespace AdmFralsetech.Web.Controllers;
// Firma: FRANCO LARA - 05/12/2026 | Inicio de AdmFralsetech.
// Modificado: FRANCO LARA - 08/12/2026 | Panel con indicadores, alertas, próximas acciones y accesos rápidos según perfil.
[Authorize]
public sealed class HomeController(IDashboardRepository dashboard, IElectronicInvoicing electronic) : Controller
{
    public async Task<IActionResult> Index(CancellationToken ct)
    {
        var data = await dashboard.GetAsync(User.FindFirstValue(ClaimTypes.NameIdentifier)!, ct);
        ViewData["CertificateReady"] = electronic.Configured;
        return View(data);
    }

    [AllowAnonymous, Route("/Error")]
    public IActionResult Error(){Response.StatusCode=500;return View("~/Views/Shared/Error.cshtml");}
}
