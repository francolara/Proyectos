using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;

namespace GestionServicios.Web.Controllers;

[Authorize]
[Route("Utilitario")]
public sealed class UtilityController : Controller
{
    [HttpGet("UnirPdf")]
    public IActionResult MergePdf() => View();
}
