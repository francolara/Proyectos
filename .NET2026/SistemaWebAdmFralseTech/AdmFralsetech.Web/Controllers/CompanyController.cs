// Firma: FRANCO LARA - 05/12/2026 | Configuración de FralseTech: emisor, cotización, firmas, correlativo de cotizaciones y series de comprobantes.
using System.Globalization;
using System.Security.Claims;
using System.Text.Json;
using AdmFralsetech.Application.Maintenance;
using AdmFralsetech.Web.Security;
using AdmFralsetech.Web.Services;
using AdmFralsetech.Web.ViewModels.Maintenance;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
namespace AdmFralsetech.Web.Controllers;

[Authorize(Policy = "perm:CONFIGURACION.CONSULTAR")]
[Route("Configuracion/Empresa")]
public sealed class CompanyController(ICompanySettingsRepository repository, IMaintenanceRepository maintenance, IDocumentFileStore files) : Controller
{
    private string Actor => User.FindFirstValue(ClaimTypes.NameIdentifier)!;
    private bool CanEdit => User.HasClaim(AccessService.PermissionClaim, "CONFIGURACION.EDITAR");

    private async Task<IReadOnlyDictionary<string, IReadOnlyList<CatalogOption>>> Catalogs(CancellationToken ct)
        => new Dictionary<string, IReadOnlyList<CatalogOption>>(await maintenance.CatalogsAsync(Actor, ct)) { ["SunatEnvironment"] = CompanySettings.SunatEnvironments };

    [HttpGet("")]
    public async Task<IActionResult> Index(int page = 1, CancellationToken ct = default)
    {
        if (page is < 1 or > 100000000) return BadRequest();
        var record = await repository.GetAsync(Actor, page, ct);
        var input = new MaintenanceEditInput { Id = record is null ? null : 1, RowVersion = record?.Text("VersionFila") };
        foreach (var field in CompanySettings.Definition.Fields) input.Fields[field.Name] = record is null ? field.Default : record.Text(field.Name);
        if (record is null) input.Fields["SubtituloCotizacion"] = CompanySettings.DefaultSubtitle;
        return View(new CompanyModel(input, record, CanEdit, page) { Catalogs = await Catalogs(ct), Signatures = await repository.ListBudgetSignaturesAsync(Actor, ct) });
    }

    [HttpPost("Guardar")]
    [Authorize(Policy = "perm:CONFIGURACION.EDITAR")]
    public async Task<IActionResult> Save(MaintenanceEditInput input, CancellationToken ct)
    {
        var validation = MaintenanceInput.Validate(CompanySettings.Definition, input.Fields, input.Id, input.RowVersion);
        foreach (var issue in validation.Issues) ModelState.AddModelError(issue.Field.Length == 0 ? "" : "Fields[" + issue.Field + "]", issue.Message);
        var ruc = input.Fields.GetValueOrDefault("Ruc")?.Trim();
        if (ruc?.Length != 11 || ruc.Any(c => c is < '0' or > '9')) ModelState.AddModelError("Fields[Ruc]", "El RUC debe tener once dígitos.");
        var establishment = input.Fields.GetValueOrDefault("CodigoEstablecimiento")?.Trim();
        if (establishment?.Length != 4 || !establishment.All(char.IsAsciiDigit)) ModelState.AddModelError("Fields[CodigoEstablecimiento]", "El código de establecimiento tiene cuatro dígitos.");
        if (input.Fields.GetValueOrDefault("AmbienteSunat") is not ("BETA" or "PRODUCCION")) ModelState.AddModelError("Fields[AmbienteSunat]", "Selecciona el ambiente SUNAT.");
        if (input.Id.HasValue && input.Id != 1) ModelState.AddModelError("", "Configuración no válida.");
        if (ModelState.IsValid)
        {
            try
            {
                await repository.SaveAsync(Actor, validation.Payload, validation.Version, ct);
                TempData["SuccessMessage"] = "Configuración guardada. Los documentos emitidos conservan sus datos.";
                return RedirectToAction(nameof(Index));
            }
            catch (MaintenanceException error) { ModelState.AddModelError("", error.Message); }
        }
        return View("Index", new CompanyModel(input, await repository.GetAsync(Actor, 1, ct), CanEdit, 1) { Catalogs = await Catalogs(ct), Signatures = await repository.ListBudgetSignaturesAsync(Actor, ct) });
    }

    [HttpGet("CorrelativoCotizacion")]
    public async Task<IActionResult> QuotationNumber(CancellationToken ct)
    {
        var current = await repository.GetQuotationNumberingAsync(Actor, ct);
        if (current is null) return NotFound();
        return View(new QuotationNumberModel(current, CanEdit, current.Prefijo, current.IncluyeAnio, current.ReiniciaAnual, current.Digitos, "", null));
    }

    [HttpPost("CorrelativoCotizacion")]
    [Authorize(Policy = "perm:CONFIGURACION.EDITAR")]
    public async Task<IActionResult> SaveQuotationNumber(string? prefix, bool includeYear, bool yearlyReset, int digits, string? next, string? reason, string? rowVersion, CancellationToken ct)
    {
        var current = await repository.GetQuotationNumberingAsync(Actor, ct);
        if (current is null) return NotFound();
        prefix = prefix?.Trim().ToUpperInvariant();
        reason = reason?.Trim();
        if (prefix is not { Length: > 0 and <= 10 } || !prefix.All(char.IsAsciiLetterOrDigit)) ModelState.AddModelError("prefix", "El prefijo admite hasta 10 letras o números.");
        if (digits is < 3 or > 8) ModelState.AddModelError("digits", "Elige entre 3 y 8 dígitos.");
        if (!long.TryParse(next, NumberStyles.None, CultureInfo.InvariantCulture, out var number) || number < 1 || number.ToString(CultureInfo.InvariantCulture).Length > digits)
            ModelState.AddModelError("next", "Ingresa un número positivo que quepa en los dígitos elegidos.");
        if (reason is not { Length: > 0 and <= 1000 }) ModelState.AddModelError("reason", "Escribe un motivo de hasta 1000 caracteres.");
        byte[]? version = null;
        try { version = Convert.FromBase64String(rowVersion ?? ""); } catch (FormatException) { }
        if (version?.Length != 8) ModelState.AddModelError("", "Vuelve a abrir el correlativo antes de guardarlo.");
        if (ModelState.IsValid)
        {
            try
            {
                var payload = JsonSerializer.Serialize(new { Prefijo = prefix, IncluyeAnio = includeYear, ReiniciaAnual = yearlyReset, Digitos = digits, Siguiente = number, Motivo = reason });
                await repository.SaveQuotationNumberingAsync(Actor, payload, version!, ct);
                TempData["SuccessMessage"] = "Correlativo de cotizaciones actualizado.";
                return RedirectToAction(nameof(QuotationNumber));
            }
            catch (MaintenanceException error) { ModelState.AddModelError("", error.Message); }
        }
        return View(nameof(QuotationNumber), new QuotationNumberModel(current, CanEdit, prefix ?? "", includeYear, yearlyReset, digits, next ?? "", reason));
    }

    [HttpGet("Series")]
    public async Task<IActionResult> Series(CancellationToken ct)
        => View(new SeriesModel(await repository.ListSeriesAsync(Actor, ct), CanEdit));

    [HttpPost("Series")]
    [Authorize(Policy = "perm:CONFIGURACION.EDITAR")]
    public async Task<IActionResult> AddSeries(string? tipo, string? serie, CancellationToken ct)
    {
        serie = serie?.Trim().ToUpperInvariant();
        var prefixOk = tipo switch { "01" => serie?.StartsWith('F') == true, "03" => serie?.StartsWith('B') == true, "07" => serie is ['F' or 'B', ..], _ => false };
        if (serie is not { Length: 4 } || !serie.All(char.IsAsciiLetterOrDigit) || !prefixOk)
            ModelState.AddModelError("", "La serie tiene 4 caracteres: F para facturas, B para boletas y F o B para notas de crédito según el comprobante que modifican.");
        if (ModelState.IsValid)
        {
            try
            {
                await repository.AddSeriesAsync(Actor, tipo!, serie!, ct);
                TempData["SuccessMessage"] = "Serie guardada.";
                return RedirectToAction(nameof(Series));
            }
            catch (MaintenanceException error) { ModelState.AddModelError("", error.Message); }
        }
        return View(nameof(Series), new SeriesModel(await repository.ListSeriesAsync(Actor, ct), CanEdit));
    }

    [HttpPost("Firma")]
    [Authorize(Policy = "perm:CONFIGURACION.EDITAR")]
    [RequestSizeLimit(2300000)]
    public async Task<IActionResult> UploadSignature(IFormFile? signature, string? signatureName, bool defaultSignature, CancellationToken ct)
    {
        try
        {
            signatureName = signatureName?.Trim();
            if (signatureName is not { Length: > 0 and <= 150 }) throw new MaintenanceException("Escribe un nombre de hasta 150 caracteres para identificar la firma.");
            if (signature is null) throw new MaintenanceException("Selecciona una firma JPG o PNG.");
            await BudgetSignature.ValidateAsync(signature, ct);
            var metadata = await files.SaveAsync(signature, new("firma", "FIRMA", "Firma", "CONFIGURACION"), Guid.NewGuid(), ct, DocumentUploadRules.Folder("FIRMA", "Firma"));
            await repository.SaveBudgetSignatureAsync(Actor, signatureName, JsonSerializer.Serialize(metadata), defaultSignature, null, null, ct);
            TempData["SuccessMessage"] = "Firma agregada. Podrás elegirla al preparar una cotización.";
        }
        catch (MaintenanceException error) { TempData["Notice"] = error.Message; }
        return RedirectToAction(nameof(Index));
    }

    [HttpPost("Firma/Estado")]
    [Authorize(Policy = "perm:CONFIGURACION.EDITAR")]
    public async Task<IActionResult> SignatureState(long id, bool? active, CancellationToken ct)
    {
        try
        {
            await repository.SaveBudgetSignatureAsync(Actor, null, null, active is null, id, active, ct);
            TempData["SuccessMessage"] = active is null ? "Firma predeterminada actualizada." : "Estado de la firma actualizado.";
        }
        catch (MaintenanceException error) { TempData["Notice"] = error.Message; }
        return RedirectToAction(nameof(Index));
    }

    [HttpGet("Firma")]
    public async Task<IActionResult> Signature(long? id, CancellationToken ct)
    {
        var file = id.HasValue
            ? JsonSerializer.Deserialize<AdmFralsetech.Application.Followup.DocumentAttachment>(
                (await repository.ListBudgetSignaturesAsync(Actor, ct)).FirstOrDefault(item => item.FirmaId == id)?.ArchivoJson ?? "null")
            : BudgetSignature.Metadata(await repository.GetAsync(Actor, 1, ct));
        if (file is null) return NotFound();
        try
        {
            var bytes = await files.ReadAsync(file, ct);
            if (bytes is null) return NotFound();
            Response.Headers.CacheControl = "no-store";
            return File(bytes, file.TipoContenido);
        }
        catch (MaintenanceException error) { return Conflict(error.Message); }
    }
}
