// Firma: FRANCO LARA - 05/12/2026 | Cotizaciones: listado con KPI por estado, formulario con ítems, hitos y secciones, ficha con estados y versiones, impresión A4 y listado.
using System.Globalization;
using System.Security.Claims;
using System.Text.Json;
using AdmFralsetech.Application.Commercial;
using AdmFralsetech.Application.Maintenance;
using AdmFralsetech.Web.Security;
using AdmFralsetech.Web.Services;
using AdmFralsetech.Web.ViewModels.Commercial;
using AdmFralsetech.Web.ViewModels.Reporting;
using AdmFralsetech.Web.ViewModels.Shared;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;

namespace AdmFralsetech.Web.Controllers;

[Authorize(Policy = "perm:COTIZACIONES.CONSULTAR")]
[Route("Comercial/Cotizaciones")]
public sealed class QuotationsController(IQuotationRepository quotations, ICommercialParametersRepository parameters,
    IMaintenanceRepository maintenance, ILogger<QuotationsController> logger) : Controller
{
    private string Actor => User.FindFirstValue(ClaimTypes.NameIdentifier)!;
    private bool Can(string permission) => User.HasClaim(AccessService.PermissionClaim, permission);
    private static DateOnly Today => DateOnly.FromDateTime(TimeZoneInfo.ConvertTime(DateTimeOffset.UtcNow, TimeZoneInfo.FindSystemTimeZoneById("America/Lima")).DateTime);

    [HttpGet("")]
    public async Task<IActionResult> Index(string? search, string? state, int page = 1, bool print = false, CancellationToken ct = default)
    {
        if (search?.Length > 200 || page is < 1 or > 100000000 || !string.IsNullOrEmpty(state) && !QuotationStates.Filter.Contains(state)) return BadRequest();
        if (print)
        {
            if (!Can("REPORTES.IMPRIMIR")) return Forbid();
            try
            {
                var all = await ListingReport.AllAsync(async number =>
                {
                    var data = await quotations.ListAsync(Actor, search, state, null, number, ct);
                    return ((IReadOnlyList<QuotationRow>)data.Rows, data.Total);
                }, row => row.Id);
                return View("ListingReport", new ListingReport("Cotizaciones",
                    [ListingReport.Filter("Búsqueda", search), ListingReport.Filter("Estado", string.IsNullOrEmpty(state) ? null : QuotationStates.Label(state))], all.Count,
                    new ListingTable(null, ["Número", "Versión", "Emisión", "Vence", "Cliente", "Asunto", "Moneda", "Total", "Estado", "Registrado por"],
                        all.Select(row => new[] { row.Numero, "v" + row.Version, Display.Date(row.FechaEmision), Display.Date(row.FechaVencimiento), row.ClienteCodigo + " · " + row.ClienteNombre,
                            row.Asunto, row.Moneda, Display.Money(row.Total), QuotationStates.Label(row.Estado), row.UsuarioRegistro }))));
            }
            catch (MaintenanceException error) { return BadRequest(error.Message); }
        }
        QuotationPage result = new([], 0, page, new Dictionary<string, long>());
        string? failure = null;
        try { result = await quotations.ListAsync(Actor, search, state, null, page, ct); }
        catch (CommercialException error) { failure = error.Message; }
        catch (Exception error) when (error is not OperationCanceledException)
        { logger.LogError(error, "No se pudo listar cotizaciones"); failure = "No se pudo cargar el listado. Vuelve a intentarlo."; }
        var canModify = Can("COTIZACIONES.MODIFICAR");
        return View(new QuotationListModel
        {
            Search = search ?? "", State = state ?? "", CanCreate = Can("COTIZACIONES.CREAR"), CanPrint = Can("REPORTES.IMPRIMIR"),
            Kpis = QuotationStates.Filter.Select(code => new StateKpi(code, QuotationStates.Label(code), result.ByState.GetValueOrDefault(code))).ToList(),
            Grid = new GridModel
            {
                Label = "Cotizaciones", Controller = "Quotations", ConsultEditAction = "Edit", Page = page, TotalRecords = result.Total, Error = failure,
                Query = new() { ["search"] = search ?? "", ["state"] = state ?? "" },
                Headers = ["Número", "Emisión · vence", "Cliente", "Asunto", "Total", "Estado", "Registro", "Actualización"],
                Rows = result.Rows.Select(row => new GridRow(row.Id.ToString(CultureInfo.InvariantCulture),
                    [$"{row.Numero} · v{row.Version}", $"{Display.Date(row.FechaEmision)} · {Display.Date(row.FechaVencimiento)}", $"{row.ClienteCodigo} · {row.ClienteNombre}",
                     row.Asunto, Display.Money(row.Simbolo, row.Total), QuotationStates.Label(row.Estado),
                     $"{PeruDate.Display(row.FechaRegistro)} · {row.UsuarioRegistro}",
                     row.FechaActualizacion.HasValue ? $"{PeruDate.Display(row.FechaActualizacion.Value)} · {row.UsuarioActualizacion}" : "—"],
                    CanView: true, CanEdit: canModify && row.Estado == "BORRADOR",
                    Actions: Can("COTIZACIONES.IMPRIMIR") ? [new GridAction("Imprimir", Url.Action(nameof(Print), new { id = row.Id })!, NewTab: true)] : null)).ToList()
            }
        });
    }

    [HttpGet("Nueva")]
    [Authorize(Policy = "perm:COTIZACIONES.CREAR")]
    public async Task<IActionResult> New(long? clientId, CancellationToken ct)
    {
        var company = await parameters.GetAsync(Actor, Today, ct);
        var input = new QuotationForm
        {
            FechaEmision = Today.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), ValidezDias = company.ValidezCotizacionDias,
            Consideraciones = company.ConsideracionesCotizacion, NombreFirmante = company.NombreFirmante, CargoFirmante = company.CargoFirmante,
            ClienteId = clientId, Items = [new()], Hitos = [new() { Descripcion = "Adelanto a la aceptación", Porcentaje = "50" }, new() { Descripcion = "Contra entrega y conformidad", Porcentaje = "50" }],
            Secciones = QuotationRules.DefaultSections.Select(title => new QuotationSectionForm { Titulo = title }).ToList()
        };
        if (clientId > 0 && await maintenance.GetAsync(MaintenanceDefinitions.Find("clientes")!, Actor, clientId.Value, cancellationToken: ct) is { } client)
            input.ClienteLabel = client.Text("Codigo") + " · " + client.Text("Descripcion");
        return await FormView(input, null, null, company, [], ct);
    }

    [HttpGet("{id:long}/Editar")]
    [Authorize(Policy = "perm:COTIZACIONES.MODIFICAR")]
    public async Task<IActionResult> Edit(long id, CancellationToken ct)
    {
        var record = await quotations.GetAsync(Actor, id, ct);
        if (record is null) return NotFound();
        if (!record.Editable) { TempData["Notice"] = "Solo se edita la versión vigente en borrador. Crea una nueva versión para cambiarla."; return RedirectToAction(nameof(Details), new { id }); }
        var input = new QuotationForm
        {
            Id = record.Id, RowVersion = record.VersionFila, ClienteId = record.ClienteId, ClienteLabel = record.ClienteCodigo + " · " + record.ClienteNombre,
            ContactoId = record.ContactoId, FechaEmision = record.FechaEmision.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), ValidezDias = record.ValidezDias,
            Moneda = record.Moneda, PreciosIncluyenIGV = record.PreciosIncluyenIGV, Asunto = record.Asunto, Resumen = record.Resumen,
            CondicionesPago = record.CondicionesPago, PlazoEntrega = record.PlazoEntrega, Consideraciones = record.Consideraciones,
            NombreFirmante = record.NombreFirmante, CargoFirmante = record.CargoFirmante,
            Items = record.Items.Select(item => new QuotationItemForm
            {
                Seccion = item.Seccion, ProductoId = item.ProductoId, Descripcion = item.Descripcion, DescripcionLarga = item.DescripcionLarga, Modalidad = item.Modalidad,
                Cantidad = Numbers.Plain(item.Cantidad, 4).TrimEnd('0').TrimEnd('.'), UnidadMedida = item.UnidadMedida, PrecioUnitario = Numbers.Plain(item.PrecioUnitario, 2),
                AfectacionIGV = item.AfectacionIGV, CodigoDetraccion = item.CodigoDetraccion, Opcional = item.Opcional
            }).ToList(),
            Hitos = record.Hitos.Select(item => new QuotationMilestoneForm { Descripcion = item.Descripcion, Porcentaje = item.Porcentaje.ToString("0.##", CultureInfo.InvariantCulture) }).ToList(),
            Secciones = record.Secciones.Select(item => new QuotationSectionForm { Titulo = item.Titulo, Contenido = item.Contenido }).ToList()
        };
        foreach (var title in QuotationRules.DefaultSections.Where(title => input.Secciones.All(section => section.Titulo != title)))
            input.Secciones.Add(new() { Titulo = title });
        return await FormView(input, record.Titulo, record.Numero, null, [], ct);
    }

    [HttpPost("Guardar")]
    [ValidateAntiForgeryToken]
    public async Task<IActionResult> Save(QuotationForm input, CancellationToken ct)
    {
        if (!Can(input.Id.HasValue ? "COTIZACIONES.MODIFICAR" : "COTIZACIONES.CREAR")) return Forbid();
        input.Items ??= []; input.Hitos ??= []; input.Secciones ??= [];
        var date = DateOnly.TryParseExact(input.FechaEmision, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var issued) ? issued : Today;
        CommercialParameters company;
        try { company = await parameters.GetAsync(Actor, date, ct); }
        catch (CommercialException error) { return await FormView(input, null, null, null, [error.Message], ct); }
        if (company.TasaIGV is not { } rate) return await FormView(input, null, null, company, ["No hay una tasa de IGV vigente para la fecha de emisión."], ct);
        var build = QuotationRules.Build(input, rate);
        if (build.Issues.Count > 0) return await FormView(input, null, null, company, build.Issues.Select(issue => issue.Message).Distinct().ToList(), ct);
        try
        {
            var id = await quotations.SaveAsync(Actor, input.Id, build.Version, build.Payload, ct);
            TempData["Notice"] = input.Id.HasValue ? "Cotización actualizada." : "Cotización registrada en borrador.";
            return RedirectToAction(nameof(Details), new { id });
        }
        catch (CommercialException error) { return await FormView(input, null, null, company, [error.Message], ct); }
        catch (Exception error) when (error is not OperationCanceledException)
        {
            logger.LogError(error, "No se pudo guardar la cotización");
            return await FormView(input, null, null, company, ["No se pudo confirmar el guardado. Revisa el listado antes de reintentar."], ct);
        }
    }

    [HttpGet("{id:long}")]
    public async Task<IActionResult> Details(long id, CancellationToken ct)
    {
        var record = await quotations.GetAsync(Actor, id, ct);
        if (record is null) return NotFound();
        return View(new QuotationDetailModel
        {
            Record = record, CanEdit = Can("COTIZACIONES.MODIFICAR"), CanChangeState = Can("COTIZACIONES.ESTADO"), CanPrint = Can("COTIZACIONES.IMPRIMIR"),
            CanInvoice = Can("COMPROBANTES.CREAR"), CanCreate = Can("COTIZACIONES.CREAR")
        });
    }

    [HttpPost("{id:long}/Estado")]
    [ValidateAntiForgeryToken]
    [Authorize(Policy = "perm:COTIZACIONES.ESTADO")]
    public async Task<IActionResult> State(long id, string? rowVersion, string? state, string? reason, CancellationToken ct)
    {
        if (state is not ("ENVIADA" or "ACEPTADA" or "RECHAZADA" or "VENCIDA") || reason?.Length > 500 || Version(rowVersion) is not { } version) return BadRequest();
        try
        {
            await quotations.ChangeStateAsync(Actor, id, version, state, string.IsNullOrWhiteSpace(reason) ? null : reason.Trim(), ct);
            TempData["Notice"] = $"Cotización marcada como {QuotationStates.Label(state).ToLowerInvariant()}.";
        }
        catch (CommercialException error) { TempData["Error"] = error.Message; }
        return RedirectToAction(nameof(Details), new { id });
    }

    [HttpPost("{id:long}/NuevaVersion")]
    [ValidateAntiForgeryToken]
    [Authorize(Policy = "perm:COTIZACIONES.MODIFICAR")]
    public async Task<IActionResult> NewVersion(long id, string? rowVersion, CancellationToken ct)
    {
        if (Version(rowVersion) is not { } version) return BadRequest();
        try
        {
            var newId = await quotations.NewVersionAsync(Actor, id, version, ct);
            TempData["Notice"] = "Nueva versión creada en borrador. La anterior queda reemplazada.";
            return RedirectToAction(nameof(Edit), new { id = newId });
        }
        catch (CommercialException error) { TempData["Error"] = error.Message; return RedirectToAction(nameof(Details), new { id }); }
    }

    [HttpGet("{id:long}/Imprimir")]
    [Authorize(Policy = "perm:COTIZACIONES.IMPRIMIR")]
    public async Task<IActionResult> Print(long id, CancellationToken ct)
    {
        var record = await quotations.GetAsync(Actor, id, ct);
        if (record is null) return NotFound();
        var company = await parameters.GetAsync(Actor, record.FechaEmision, ct);
        return View(new QuotationPrintModel { Record = record, Company = company, HasSignature = !string.IsNullOrWhiteSpace(company.FirmaDocumentoJson) });
    }

    /// <summary>Datos del producto para completar el ítem: precio, unidad, afectación, detracción y modalidad.</summary>
    [HttpGet("Producto/{id:long}")]
    public async Task<IActionResult> Product(long id, CancellationToken ct)
    {
        var product = await maintenance.GetAsync(MaintenanceDefinitions.Find("productos")!, Actor, id, cancellationToken: ct);
        if (product is null) return NotFound();
        static bool Flag(string text) => text is "true" or "True" or "1";
        return Json(new
        {
            id, codigo = product.Text("Codigo"), descripcion = product.Text("Descripcion"), descripcionLarga = product.Text("DescripcionLarga"),
            unidad = product.Text("UnidadMedida"), afectacion = product.Text("AfectacionIGV"), precio = product.Text("PrecioReferencial"), moneda = product.Text("Moneda"),
            incluyeIgv = Flag(product.Text("PrecioIncluyeIGV")), modalidad = product.Text("Modalidad"),
            detraccion = Flag(product.Text("AfectoDetraccion")) ? product.Text("CodigoDetraccion") : ""
        });
    }

    private static byte[]? Version(string? text)
    {
        try { return Convert.FromBase64String(text ?? "") is { Length: 8 } bytes ? bytes : null; }
        catch (FormatException) { return null; }
    }

    private async Task<IActionResult> FormView(QuotationForm input, string? title, string? number, CommercialParameters? company, IReadOnlyList<string> errors, CancellationToken ct)
    {
        var date = DateOnly.TryParseExact(input.FechaEmision, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var issued) ? issued : Today;
        try { company ??= await parameters.GetAsync(Actor, date, ct); } catch (CommercialException) { company = new(); }
        if (input.ClienteId > 0 && string.IsNullOrEmpty(input.ClienteLabel)
            && await maintenance.GetAsync(MaintenanceDefinitions.Find("clientes")!, Actor, input.ClienteId.Value, cancellationToken: ct) is { } client)
            input.ClienteLabel = client.Text("Codigo") + " · " + client.Text("Descripcion");
        if (input.Items.Count == 0) input.Items.Add(new());
        if (errors.Count > 0) Response.StatusCode = 422;
        return View("Form", new QuotationFormModel
        {
            Input = input, Title = title ?? (input.Id.HasValue ? "Editar cotización" : "Nueva cotización"), Numero = number,
            Rate = company.TasaIGV ?? 0.18m, ExchangeRate = company.TipoCambio, Errors = errors,
            Catalogs = await maintenance.CatalogsAsync(Actor, ct)
        });
    }
}

/// <summary>Firma registrada en la empresa para imprimir cotizaciones y comprobantes.</summary>
[Authorize]
[Route("Comercial/Firma")]
public sealed class CommercialSignatureController(ICommercialParametersRepository parameters, IDocumentFileStore files) : Controller
{
    [HttpGet("")]
    public async Task<IActionResult> Index(CancellationToken ct)
    {
        if (!User.HasClaim(AccessService.PermissionClaim, "COTIZACIONES.CONSULTAR") && !User.HasClaim(AccessService.PermissionClaim, "COMPROBANTES.CONSULTAR")) return Forbid();
        var company = await parameters.GetAsync(User.FindFirstValue(ClaimTypes.NameIdentifier)!, DateOnly.FromDateTime(DateTime.UtcNow), ct);
        if (string.IsNullOrWhiteSpace(company.FirmaDocumentoJson)) return NotFound();
        var file = JsonSerializer.Deserialize<AdmFralsetech.Application.Followup.DocumentAttachment>(company.FirmaDocumentoJson);
        if (file is null) return NotFound();
        try
        {
            var bytes = await files.ReadAsync(file, ct);
            if (bytes is null) return NotFound();
            Response.Headers.CacheControl = "private, max-age=300";
            return File(bytes, file.TipoContenido);
        }
        catch (MaintenanceException) { return NotFound(); }
    }
}
