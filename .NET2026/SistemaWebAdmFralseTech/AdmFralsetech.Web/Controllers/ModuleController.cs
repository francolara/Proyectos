using AdmFralsetech.Web.Navigation;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
namespace AdmFralsetech.Web.Controllers;
[Authorize]
public sealed class ModuleController(IAuthorizationService authorization) : Controller
{
    [HttpGet("/modulo/{code}")]
    public async Task<IActionResult> Index(string code)
    {
        var entry = AdmMenu.Items.FirstOrDefault(item => string.Equals(item.Code, code, StringComparison.OrdinalIgnoreCase));
        if (entry is null) return NotFound();
        if (code == "usuarios" && !User.HasClaim(Security.AccessService.PermissionClaim, "USUARIOS.CONSULTAR") &&
            User.HasClaim(Security.AccessService.PermissionClaim, "PERFILES.CONSULTAR"))
            return RedirectToAction("Index", "Profiles");
        if (!(await authorization.AuthorizeAsync(User, null, "perm:" + entry.Permission)).Succeeded)
        { Response.StatusCode = 403; return View("~/Views/Shared/Denied.cshtml"); }
        if (AdmFralsetech.Application.Maintenance.MaintenanceDefinitions.Find(code) is not null)
            return RedirectToAction("Index", "Master", new { entity = code });
        if (code == "configuracion") return RedirectToAction("Index", "Company");
        if (code == "usuarios") return RedirectToAction("Index", "Users");
        if (code == "auditoria") return RedirectToAction("Index", "Audit");
        if (code == "cotizaciones") return RedirectToAction("Index", "Quotations");
        if (code == "comprobantes") return RedirectToAction("Index", "Invoices");
        if (code == "sunat") return RedirectToAction("Index", "Sunat");
        return View(entry);
    }
}
