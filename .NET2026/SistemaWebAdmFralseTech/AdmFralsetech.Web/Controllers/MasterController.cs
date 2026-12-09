// Firma: FRANCO LARA - 05/12/2026 | Maestros de FralseTech: clientes, contactos por cliente, tipo de cambio y productos y servicios, con listado, ficha, ayuda e impresión.
using System.Security.Claims;
using AdmFralsetech.Application.Maintenance;
using AdmFralsetech.Web.Security;
using AdmFralsetech.Web.ViewModels.Maintenance;
using AdmFralsetech.Web.ViewModels.Reporting;
using AdmFralsetech.Web.ViewModels.Shared;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;

namespace AdmFralsetech.Web.Controllers;

[Authorize]
[Route("Maestros/{entity}")]
public sealed class MasterController(IMaintenanceRepository repository, ILogger<MasterController> logger) : Controller
{
    private static readonly string[] AuditHeaders = ["Registro", "Registrado por", "Actualización", "Actualizado por"];
    private string Actor => User.FindFirstValue(ClaimTypes.NameIdentifier)!;
    private bool Allowed(EntityDefinition definition, string action) => User.HasClaim(AccessService.PermissionClaim, definition.Permission + "." + action);
    private string Back(string? url, string entity) => Url.IsLocalUrl(url) ? url! : Url.Action(nameof(Index), new { entity })!;
    private static bool ValidPage(int page) => page is >= 1 and <= 100000000;

    private static string[] Headers(string entity) => entity switch
    {
        "clientes" => ["Código", "Cliente", "Documento", "Dirección", "Estado"],
        "contactos" => ["Código", "Contacto", "Cargo · correo · teléfono", "Recibe", "Código de cliente", "Cliente", "Estado"],
        "productos" => ["Código", "Descripción", "Tipo · unidad", "Precio · detracción", "Estado"],
        _ => ["Fecha", "Compra", "Venta", "Fuente"]
    };

    private static string[] Cells(string entity, MaintenanceRow row) => entity switch
    {
        "clientes" => [row.Code, row.Description, row.Extra ?? "—", row.Detail ?? "—", Status(row.Status)],
        "contactos" => [row.Code, row.Description, row.Extra ?? "—", row.Detail ?? "—", row.ClientCode ?? "—", row.ClientName ?? "—", Status(row.Status)],
        "productos" => [row.Code, row.Description, row.Extra ?? "—", row.Detail ?? "—", Status(row.Status)],
        _ => [row.Code, row.Description, row.Extra ?? "—", row.Detail ?? "—"]
    };

    private static string Status(string status) => status switch { "ACTIVO" => "Activo", "INACTIVO" => "Inactivo", _ => status };

    private static string[] AuditCells(MaintenanceRow row) =>
        [PeruDate.Display(row.CreatedAt), row.CreatedBy, row.UpdatedAt.HasValue ? PeruDate.Display(row.UpdatedAt.Value) : "—", row.UpdatedBy ?? "—"];

    [HttpGet("")]
    public async Task<IActionResult> Index(string entity, string? search, int page = 1, long? parentId = null, bool print = false, CancellationToken ct = default)
    {
        var definition = MaintenanceDefinitions.Find(entity);
        if (definition is null) return NotFound();
        if (!Allowed(definition, "CONSULTAR")) return Forbid();
        if (!ModelState.IsValid || !ValidPage(page) || search?.Length > 200 || parentId <= 0 || parentId.HasValue && definition.ParentField is null) return BadRequest();
        var canPrint = User.HasClaim(AccessService.PermissionClaim, "REPORTES.IMPRIMIR");
        string? parentLabel = null;
        if (parentId.HasValue)
            parentLabel = (await repository.GetAsync(MaintenanceDefinitions.Find("clientes")!, Actor, parentId.Value, cancellationToken: ct)) is { } client
                ? client.Text("Codigo") + " · " + client.Text("Descripcion") : null;
        if (print)
        {
            if (!canPrint) return Forbid();
            try { return await ListingPrint(definition, search, parentId, parentLabel, ct); }
            catch (MaintenanceException ex) { return BadRequest(ex.Message); }
        }
        MaintenancePage data = new([], 0, page);
        string? error = null;
        try { data = await repository.ListAsync(definition, Actor, search, page, parentId, cancellationToken: ct); }
        catch (MaintenanceException ex) { error = ex.Message; }
        catch (Exception ex) when (ex is not OperationCanceledException)
        { logger.LogError(ex, "No se pudo consultar {Entity}", entity); error = "No se pudo cargar el listado. Vuelve a intentarlo."; }
        var query = new Dictionary<string, string> { ["entity"] = entity, ["search"] = search ?? "" };
        if (parentId.HasValue) query["parentId"] = parentId.Value.ToString();
        var returnUrl = Url.Action(nameof(Index), new { entity, search, page, parentId })!;
        var canEdit = Allowed(definition, "MODIFICAR");
        return View(new MaintenanceListModel
        {
            Entity = definition, Search = search ?? "", ParentId = parentId, ParentLabel = parentLabel,
            CanEdit = Allowed(definition, "CREAR"), CanPrint = canPrint,
            Grid = new GridModel
            {
                Label = definition.Title, Controller = "Master", ConsultEditAction = "Edit", Query = query,
                RowQuery = new() { ["entity"] = entity, ["returnUrl"] = returnUrl },
                Headers = [.. Headers(entity), .. AuditHeaders],
                Rows = data.Rows.Select(row => new GridRow(row.Id.ToString(), [.. Cells(entity, row), .. AuditCells(row)], true, canEdit)).ToArray(),
                TotalRecords = data.Total, Page = page, Error = error
            }
        });
    }

    private async Task<IActionResult> ListingPrint(EntityDefinition definition, string? search, long? parentId, string? parentLabel, CancellationToken ct)
    {
        var entries = await ListingReport.AllAsync(async page =>
        {
            var data = await repository.ListAsync(definition, Actor, search, page, parentId, cancellationToken: ct);
            return (data.Rows, data.Total);
        }, row => row.Id);
        var rows = entries.Select(row => (string[])[.. Cells(definition.Key, row), .. AuditCells(row)]).ToList();
        var filters = new List<string> { ListingReport.Filter("Buscar", search) };
        if (parentId.HasValue) filters.Add(ListingReport.Filter("Cliente", parentLabel));
        return View("ListingReport", new ListingReport(definition.Title, filters, rows.Count,
            new ListingTable(null, [.. Headers(definition.Key), .. AuditHeaders], rows)));
    }

    [HttpGet("Nuevo")]
    public async Task<IActionResult> New(string entity, long? parentId, string? returnUrl, CancellationToken ct = default)
    {
        var definition = MaintenanceDefinitions.Find(entity);
        if (definition is null) return NotFound();
        if (!Allowed(definition, "CREAR") || !Allowed(definition, "CONSULTAR")) return Forbid();
        if (parentId <= 0) return BadRequest();
        var input = new MaintenanceEditInput { ReturnUrl = Back(returnUrl, entity) };
        foreach (var field in definition.Fields) input.Fields[field.Name] = field.Default;
        if (entity == "tipos-cambio") input.Fields["Fecha"] = DateOnly.FromDateTime(TimeZoneInfo.ConvertTime(DateTimeOffset.UtcNow, TimeZoneInfo.FindSystemTimeZoneById("America/Lima")).DateTime).ToString("yyyy-MM-dd");
        if (definition.ParentField is not null && parentId.HasValue) input.Fields[definition.ParentField] = parentId.Value.ToString();
        return await Form(definition, input, null, false, 1, ct);
    }

    [HttpGet("{id:long}/Editar")]
    public Task<IActionResult> Edit(string entity, long id, string? returnUrl, CancellationToken ct = default) => Read(entity, id, false, returnUrl, 1, ct);

    [HttpGet("{id:long}")]
    public Task<IActionResult> Details(string entity, long id, string? returnUrl, int auditPage = 1, CancellationToken ct = default) => Read(entity, id, true, returnUrl, auditPage, ct);

    private async Task<IActionResult> Read(string entity, long id, bool readOnly, string? returnUrl, int auditPage, CancellationToken ct)
    {
        var definition = MaintenanceDefinitions.Find(entity);
        if (definition is null) return NotFound();
        if (!Allowed(definition, "CONSULTAR") || !readOnly && !Allowed(definition, "MODIFICAR")) return Forbid();
        if (id <= 0 || !ValidPage(auditPage)) return BadRequest();
        var record = await repository.GetAsync(definition, Actor, id, auditPage, ct);
        if (record is null) return NotFound();
        var input = new MaintenanceEditInput { Id = id, ReturnUrl = Back(returnUrl, entity), RowVersion = record.Text("VersionFila") };
        foreach (var field in definition.Fields)
            input.Fields[field.Name] = field.Kind == "Boolean" ? record.Text(field.Name).ToLowerInvariant() : record.Text(field.Name);
        return await Form(definition, input, record, readOnly, auditPage, ct);
    }

    private async Task<IActionResult> Form(EntityDefinition entity, MaintenanceEditInput input, RecordSnapshot? record, bool readOnly, int auditPage, CancellationToken ct, string? error = null)
    {
        var labels = new Dictionary<string, string>();
        foreach (var field in entity.Fields.Where(field => field.Kind == "Reference"))
        {
            var value = input.Fields.GetValueOrDefault(field.Name);
            if (!long.TryParse(value, out var id) || id <= 0) continue;
            if (record is not null && record.Text(field.Name) == value) { labels[field.Name] = record.Text(field.Name + "Label"); continue; }
            var reference = MaintenanceDefinitions.Find(field.Lookup!)!;
            if (Allowed(reference, "CONSULTAR") && await repository.GetAsync(reference, Actor, id, cancellationToken: ct) is { } selected)
                labels[field.Name] = selected.Text("Codigo") + " · " + selected.Text("Descripcion");
        }
        var catalogs = await repository.CatalogsAsync(Actor, ct);
        return View("Form", new MaintenanceFormModel
        {
            Entity = entity, Input = input, Record = record, Catalogs = catalogs, ReferenceLabels = labels, ReadOnly = readOnly,
            CanEdit = Allowed(entity, "MODIFICAR"), AuditPage = auditPage, Error = error
        });
    }

    [HttpPost("Guardar")]
    public async Task<IActionResult> Save(string entity, MaintenanceEditInput input, CancellationToken ct)
    {
        var definition = MaintenanceDefinitions.Find(entity);
        if (definition is null) return NotFound();
        if (!Allowed(definition, input.Id.HasValue ? "MODIFICAR" : "CREAR") || !Allowed(definition, "CONSULTAR")) return Forbid();
        input.ReturnUrl = Back(input.ReturnUrl, entity);
        RecordSnapshot? record = null;
        if (input.Id.HasValue)
        {
            record = await repository.GetAsync(definition, Actor, input.Id.Value, cancellationToken: ct);
            if (record is null) return NotFound();
        }
        var validated = MaintenanceInput.Validate(definition, input.Fields, input.Id, input.RowVersion);
        foreach (var issue in validated.Issues) ModelState.AddModelError(issue.Field.Length == 0 ? "" : "Fields[" + issue.Field + "]", issue.Message);
        if (ModelState.IsValid)
        {
            try
            {
                var id = await repository.SaveAsync(definition, Actor, input.Id, validated.Version, validated.Payload, ct);
                TempData["SuccessMessage"] = "Registro guardado.";
                return RedirectToAction(nameof(Details), new { entity, id, returnUrl = input.ReturnUrl });
            }
            catch (MaintenanceException ex) { ModelState.AddModelError("", ex.Message); }
        }
        return await Form(definition, input, record, false, 1, ct);
    }

    [HttpGet("Ayuda")]
    public async Task<IActionResult> Lookup(string entity, string? search, int page = 1, long? parentId = null, CancellationToken ct = default)
    {
        var definition = MaintenanceDefinitions.Find(entity);
        if (definition is null) return NotFound();
        if (!Allowed(definition, "CONSULTAR")) return Forbid();
        if (!ValidPage(page) || search?.Length > 200 || parentId <= 0) return BadRequest();
        var data = await repository.ListAsync(definition, Actor, search, page, parentId, true, ct);
        return Json(new { rows = data.Rows.Select(row => new { row.Id, row.Code, row.Description, row.Extra }), total = data.Total, page });
    }
}
