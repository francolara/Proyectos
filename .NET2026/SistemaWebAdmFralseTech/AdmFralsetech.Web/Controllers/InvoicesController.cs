// Firma: FRANCO LARA - 05/12/2026 | Comprobantes: listado con KPI, borrador (nuevo, desde cotización aceptada o nota de crédito), emisión con número de serie, firma, envío a SUNAT, baja, impresión A4 con QR y descargas XML/CDR.
using System.Globalization;
using System.Security.Claims;
using AdmFralsetech.Application.Commercial;
using AdmFralsetech.Application.Maintenance;
using AdmFralsetech.Web.Security;
using AdmFralsetech.Web.ViewModels.Commercial;
using AdmFralsetech.Web.ViewModels.Reporting;
using AdmFralsetech.Web.ViewModels.Shared;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;

namespace AdmFralsetech.Web.Controllers;

[Authorize(Policy = "perm:COMPROBANTES.CONSULTAR")]
[Route("Facturacion/Comprobantes")]
public sealed class InvoicesController(IInvoiceRepository invoices, IQuotationRepository quotations, ICommercialParametersRepository parameters,
    IMaintenanceRepository maintenance, IElectronicInvoicing electronic, ILogger<InvoicesController> logger) : Controller
{
    private string Actor => User.FindFirstValue(ClaimTypes.NameIdentifier)!;
    private bool Can(string permission) => User.HasClaim(AccessService.PermissionClaim, permission);
    private static DateOnly Today => DateOnly.FromDateTime(TimeZoneInfo.ConvertTime(DateTimeOffset.UtcNow, TimeZoneInfo.FindSystemTimeZoneById("America/Lima")).DateTime);
    private static string Iso(DateOnly date) => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

    [HttpGet("")]
    public async Task<IActionResult> Index(string? search, string? type, string? state, DateOnly? from, DateOnly? to, int page = 1, bool print = false, CancellationToken ct = default)
    {
        if (search?.Length > 200 || page is < 1 or > 100000000 || type is not (null or "" or "01" or "03" or "07")
            || !string.IsNullOrEmpty(state) && !InvoiceTypes.States.Contains(state) || from > to) return BadRequest();
        type = string.IsNullOrEmpty(type) ? null : type; state = string.IsNullOrEmpty(state) ? null : state;
        if (print)
        {
            if (!Can("REPORTES.IMPRIMIR")) return Forbid();
            try
            {
                var all = await ListingReport.AllAsync(async number =>
                {
                    var data = await invoices.ListAsync(Actor, search, type, state, from, to, number, ct);
                    return ((IReadOnlyList<InvoiceRow>)data.Rows, data.Total);
                }, row => row.Id);
                return View("ListingReport", new ListingReport("Comprobantes",
                    [ListingReport.Filter("Búsqueda", search), ListingReport.Filter("Tipo", type is null ? null : InvoiceTypes.Label(type)),
                     ListingReport.Filter("Estado", state is null ? null : InvoiceTypes.StateLabel(state)), ListingReport.Range(from, to)], all.Count,
                    new ListingTable(null, ["Comprobante", "Tipo", "Emisión", "Documento", "Cliente", "Moneda", "Total", "Estado", "SUNAT"],
                        all.Select(row => new[] { InvoiceTypes.Number(row.Serie, row.Numero), InvoiceTypes.Short(row.TipoComprobante), Display.Date(row.FechaEmision),
                            row.ClienteNumeroDocumento, row.ClienteNombre, row.Moneda, Display.Money(row.Total), InvoiceTypes.StateLabel(row.Estado),
                            row.Estado == "BORRADOR" ? "" : InvoiceTypes.SunatLabel(row.EstadoSunat) }))));
            }
            catch (MaintenanceException error) { return BadRequest(error.Message); }
        }
        InvoicePage result = new([], 0, page, new Dictionary<string, long>());
        string? failure = null;
        try { result = await invoices.ListAsync(Actor, search, type, state, from, to, page, ct); }
        catch (CommercialException error) { failure = error.Message; }
        catch (Exception error) when (error is not OperationCanceledException)
        { logger.LogError(error, "No se pudo listar comprobantes"); failure = "No se pudo cargar el listado. Vuelve a intentarlo."; }
        var query = new Dictionary<string, string> { ["search"] = search ?? "", ["type"] = type ?? "", ["state"] = state ?? "" };
        if (from.HasValue) query["from"] = Iso(from.Value);
        if (to.HasValue) query["to"] = Iso(to.Value);
        var canModify = Can("COMPROBANTES.MODIFICAR");
        return View(new InvoiceListModel
        {
            Search = search ?? "", Type = type ?? "", State = state ?? "", From = from, To = to, CanCreate = Can("COMPROBANTES.CREAR"), CanPrint = Can("REPORTES.IMPRIMIR"),
            Kpis = InvoiceTypes.States.Select(code => new StateKpi(code, InvoiceTypes.StateLabel(code), result.ByState.GetValueOrDefault(code))).ToList(),
            Grid = new GridModel
            {
                Label = "Comprobantes", Controller = "Invoices", ConsultEditAction = "Edit", Page = page, TotalRecords = result.Total, Error = failure, Query = query,
                Headers = ["Comprobante", "Emisión", "Cliente", "Total", "Estado", "SUNAT", "Registro"],
                Rows = result.Rows.Select(row => new GridRow(row.Id.ToString(CultureInfo.InvariantCulture),
                    [$"{InvoiceTypes.Short(row.TipoComprobante)} {InvoiceTypes.Number(row.Serie, row.Numero)}", Display.Date(row.FechaEmision),
                     $"{row.ClienteNumeroDocumento} · {row.ClienteNombre}", Display.Money(row.Simbolo, row.Total), InvoiceTypes.StateLabel(row.Estado),
                     row.Estado == "BORRADOR" ? "—" : InvoiceTypes.SunatLabel(row.EstadoSunat), $"{PeruDate.Display(row.FechaRegistro)} · {row.UsuarioRegistro}"],
                    CanView: true, CanEdit: canModify && row.Estado == "BORRADOR",
                    Actions: row.Estado != "BORRADOR" && Can("COMPROBANTES.IMPRIMIR") ? [new GridAction("Imprimir", Url.Action(nameof(Print), new { id = row.Id })!, NewTab: true)] : null)).ToList()
            }
        });
    }

    [HttpGet("Nuevo")]
    [Authorize(Policy = "perm:COMPROBANTES.CREAR")]
    public async Task<IActionResult> New(string type = "01", CancellationToken ct = default)
    {
        if (type is not ("01" or "03" or "07")) return BadRequest();
        var company = await parameters.GetAsync(Actor, Today, ct);
        var input = new InvoiceForm
        {
            TipoComprobante = type, Serie = company.Series.FirstOrDefault(item => item.Tipo == type)?.Serie, FechaEmision = Iso(Today),
            TipoCambio = company.TipoCambio?.ToString("0.000", CultureInfo.InvariantCulture), Items = [new()]
        };
        return await FormView(input, company, [], ct);
    }

    [HttpGet("DesdeCotizacion/{quotationId:long}")]
    [Authorize(Policy = "perm:COMPROBANTES.CREAR")]
    public async Task<IActionResult> FromQuotation(long quotationId, CancellationToken ct)
    {
        var quotation = await quotations.GetAsync(Actor, quotationId, ct);
        if (quotation is null) return NotFound();
        if (quotation.Estado != "ACEPTADA") { TempData["Error"] = "Solo se factura una cotización aceptada."; return RedirectToAction("Details", "Quotations", new { id = quotationId }); }
        var company = await parameters.GetAsync(Actor, Today, ct);
        var type = quotation.ClienteTipoDocumento == "6" ? "01" : "03";
        var input = new InvoiceForm
        {
            TipoComprobante = type, Serie = company.Series.FirstOrDefault(item => item.Tipo == type)?.Serie, ClienteId = quotation.ClienteId,
            ClienteLabel = quotation.ClienteCodigo + " · " + quotation.ClienteNombre, ContactoId = quotation.ContactoId, FechaEmision = Iso(Today),
            Moneda = quotation.Moneda, TipoCambio = company.TipoCambio?.ToString("0.000", CultureInfo.InvariantCulture), PreciosIncluyenIGV = quotation.PreciosIncluyenIGV,
            CotizacionId = quotation.Id, CotizacionNumero = quotation.Titulo, Observaciones = $"Según cotización {quotation.Numero} v{quotation.Version}: {quotation.Asunto}",
            Items = quotation.Items.Where(item => !item.Opcional).Select(item => new InvoiceItemForm
            {
                ProductoId = item.ProductoId, Codigo = item.ProductoCodigo, Descripcion = item.Descripcion, UnidadMedida = item.UnidadMedida,
                Cantidad = Numbers.Plain(item.Cantidad, 4).TrimEnd('0').TrimEnd('.'), PrecioUnitario = Numbers.Plain(item.PrecioUnitario, 2),
                AfectacionIGV = item.AfectacionIGV, CodigoDetraccion = item.CodigoDetraccion
            }).ToList()
        };
        return await FormView(input, company, [], ct);
    }

    [HttpGet("{id:long}/NotaCredito")]
    [Authorize(Policy = "perm:COMPROBANTES.CREAR")]
    public async Task<IActionResult> CreditNote(long id, CancellationToken ct)
    {
        var invoice = await invoices.GetAsync(Actor, id, ct);
        if (invoice is null) return NotFound();
        if (invoice.TipoComprobante == "07" || invoice.Estado is not ("EMITIDO" or "ACEPTADO" or "OBSERVADO"))
        { TempData["Error"] = "La nota de crédito se emite sobre una factura o boleta emitida."; return RedirectToAction(nameof(Details), new { id }); }
        var company = await parameters.GetAsync(Actor, Today, ct);
        var input = new InvoiceForm
        {
            TipoComprobante = "07", Serie = company.Series.FirstOrDefault(item => item.Tipo == "07" && item.Serie[0] == invoice.Serie[0])?.Serie,
            ClienteId = invoice.ClienteId, ClienteLabel = invoice.ClienteCodigo + " · " + invoice.ClienteNombre, ContactoId = invoice.ContactoId, FechaEmision = Iso(Today),
            Moneda = invoice.Moneda, TipoCambio = invoice.TipoCambio?.ToString("0.000", CultureInfo.InvariantCulture), PreciosIncluyenIGV = false,
            ReferenciaComprobanteId = invoice.Id, MotivoNotaCredito = "01",
            Items = invoice.Items.Select(item => new InvoiceItemForm
            {
                ProductoId = item.ProductoId, Codigo = item.Codigo, Descripcion = item.Descripcion, UnidadMedida = item.UnidadMedida,
                Cantidad = Numbers.Plain(item.Cantidad, 4).TrimEnd('0').TrimEnd('.'), PrecioUnitario = Numbers.Plain(item.ValorUnitario, 4).TrimEnd('0').TrimEnd('.'),
                AfectacionIGV = item.AfectacionIGV
            }).ToList()
        };
        return await FormView(input, company, [], ct);
    }

    [HttpGet("{id:long}/Editar")]
    [Authorize(Policy = "perm:COMPROBANTES.MODIFICAR")]
    public async Task<IActionResult> Edit(long id, CancellationToken ct)
    {
        var invoice = await invoices.GetAsync(Actor, id, ct);
        if (invoice is null) return NotFound();
        if (invoice.Estado != "BORRADOR") return RedirectToAction(nameof(Details), new { id });
        var input = new InvoiceForm
        {
            Id = invoice.Id, RowVersion = invoice.VersionFila, TipoComprobante = invoice.TipoComprobante, Serie = invoice.Serie, ClienteId = invoice.ClienteId,
            ClienteLabel = invoice.ClienteCodigo + " · " + invoice.ClienteNombre, ContactoId = invoice.ContactoId, FechaEmision = Iso(invoice.FechaEmision),
            FechaVencimiento = invoice.FechaVencimiento is { } due ? Iso(due) : null, Moneda = invoice.Moneda,
            TipoCambio = invoice.TipoCambio?.ToString("0.000", CultureInfo.InvariantCulture), PreciosIncluyenIGV = false, FormaPago = invoice.FormaPago,
            OrdenCompra = invoice.OrdenCompra, CotizacionId = invoice.CotizacionId, CotizacionNumero = invoice.CotizacionNumero, Observaciones = invoice.Observaciones,
            ReferenciaComprobanteId = invoice.ReferenciaComprobanteId, MotivoNotaCredito = invoice.MotivoNotaCredito, SustentoNotaCredito = invoice.SustentoNotaCredito,
            Items = invoice.Items.Select(item => new InvoiceItemForm
            {
                ProductoId = item.ProductoId, Codigo = item.Codigo, Descripcion = item.Descripcion, UnidadMedida = item.UnidadMedida,
                Cantidad = Numbers.Plain(item.Cantidad, 4).TrimEnd('0').TrimEnd('.'), PrecioUnitario = Numbers.Plain(item.ValorUnitario, 4).TrimEnd('0').TrimEnd('.'),
                AfectacionIGV = item.AfectacionIGV, CodigoDetraccion = item.CodigoDetraccion
            }).ToList(),
            Cuotas = invoice.Cuotas.Select(item => new InvoiceInstallmentForm { FechaVencimiento = Iso(item.FechaVencimiento), Monto = Numbers.Plain(item.Monto) }).ToList()
        };
        return await FormView(input, null, [], ct);
    }

    [HttpPost("Guardar")]
    [ValidateAntiForgeryToken]
    public async Task<IActionResult> Save(InvoiceForm input, CancellationToken ct)
    {
        if (!Can(input.Id.HasValue ? "COMPROBANTES.MODIFICAR" : "COMPROBANTES.CREAR")) return Forbid();
        input.Items ??= []; input.Cuotas ??= [];
        var date = DateOnly.TryParseExact(input.FechaEmision, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var issued) ? issued : Today;
        CommercialParameters company;
        try { company = await parameters.GetAsync(Actor, date, ct); }
        catch (CommercialException error) { return await FormView(input, null, [error.Message], ct); }
        if (company.TasaIGV is not { } rate) return await FormView(input, company, ["No hay una tasa de IGV vigente para la fecha de emisión."], ct);
        var build = InvoiceRules.Build(input, company, rate);
        if (build.Issues.Count > 0) return await FormView(input, company, build.Issues.Select(issue => issue.Message).Distinct().ToList(), ct);
        try
        {
            var id = await invoices.SaveAsync(Actor, input.Id, build.Version, build.Payload, ct);
            TempData["Notice"] = "Borrador guardado. Revísalo y emítelo para asignarle número." + (build.Summary.Notices.Count > 0 ? " " + string.Join(" ", build.Summary.Notices) : "");
            return RedirectToAction(nameof(Details), new { id });
        }
        catch (CommercialException error) { return await FormView(input, company, [error.Message], ct); }
        catch (Exception error) when (error is not OperationCanceledException)
        {
            logger.LogError(error, "No se pudo guardar el comprobante");
            return await FormView(input, company, ["No se pudo confirmar el guardado. Revisa el listado antes de reintentar."], ct);
        }
    }

    [HttpGet("{id:long}")]
    public async Task<IActionResult> Details(long id, CancellationToken ct)
    {
        var invoice = await invoices.GetAsync(Actor, id, ct);
        if (invoice is null) return NotFound();
        return View(new InvoiceDetailModel
        {
            Record = invoice, CanEdit = Can("COMPROBANTES.MODIFICAR"), CanEmit = Can("COMPROBANTES.EMITIR"), CanVoid = Can("COMPROBANTES.ANULAR"),
            CanPrint = Can("COMPROBANTES.IMPRIMIR"), CanCreate = Can("COMPROBANTES.CREAR"), ElectronicReady = electronic.Configured
        });
    }

    [HttpPost("{id:long}/Emitir")]
    [ValidateAntiForgeryToken]
    [Authorize(Policy = "perm:COMPROBANTES.EMITIR")]
    public async Task<IActionResult> Emit(long id, string? rowVersion, CancellationToken ct)
    {
        if (Version(rowVersion) is not { } version) return BadRequest();
        try
        {
            var number = await invoices.EmitAsync(Actor, id, version, ct);
            var notice = $"Comprobante emitido con el número {number:00000000}.";
            if (electronic.Configured)
            {
                try { notice += " " + await electronic.SignInvoiceAsync(Actor, id, ct); }
                catch (CommercialException error) { notice += " No se pudo firmar: " + error.Message; }
            }
            else notice += " Falta configurar el certificado digital para firmarlo y enviarlo a SUNAT.";
            TempData["Notice"] = notice;
        }
        catch (CommercialException error) { TempData["Error"] = error.Message; }
        return RedirectToAction(nameof(Details), new { id });
    }

    [HttpPost("{id:long}/Firmar")]
    [ValidateAntiForgeryToken]
    [Authorize(Policy = "perm:COMPROBANTES.EMITIR")]
    public async Task<IActionResult> Sign(long id, CancellationToken ct)
    {
        try { TempData["Notice"] = await electronic.SignInvoiceAsync(Actor, id, ct); }
        catch (CommercialException error) { TempData["Error"] = error.Message; }
        return RedirectToAction(nameof(Details), new { id });
    }

    [HttpPost("{id:long}/Enviar")]
    [ValidateAntiForgeryToken]
    [Authorize(Policy = "perm:COMPROBANTES.EMITIR")]
    public async Task<IActionResult> Send(long id, string? returnTo, CancellationToken ct)
    {
        try { TempData["Notice"] = await electronic.SendInvoiceAsync(Actor, id, ct); }
        catch (CommercialException error) { TempData["Error"] = error.Message; }
        return returnTo == "sunat" ? RedirectToAction("Index", "Sunat") : RedirectToAction(nameof(Details), new { id });
    }

    [HttpPost("{id:long}/Baja")]
    [ValidateAntiForgeryToken]
    [Authorize(Policy = "perm:COMPROBANTES.ANULAR")]
    public async Task<IActionResult> Void(long id, string? rowVersion, string? reason, [FromServices] ISunatRepository sunat, CancellationToken ct)
    {
        if (Version(rowVersion) is not { } version || string.IsNullOrWhiteSpace(reason) || reason.Length > 100) { TempData["Error"] = "Indica el motivo de la baja (hasta 100 caracteres)."; return RedirectToAction(nameof(Details), new { id }); }
        try
        {
            var summaryId = await sunat.RequestVoidAsync(Actor, id, version, reason.Trim(), ct);
            TempData["Notice"] = summaryId.HasValue
                ? "Comunicación de baja generada. Envíala a SUNAT desde la bandeja de envíos."
                : "Baja registrada: se informará en el siguiente resumen diario de boletas.";
            if (summaryId.HasValue) return RedirectToAction("Index", "Sunat");
        }
        catch (CommercialException error) { TempData["Error"] = error.Message; }
        return RedirectToAction(nameof(Details), new { id });
    }

    [HttpGet("{id:long}/Imprimir")]
    [Authorize(Policy = "perm:COMPROBANTES.IMPRIMIR")]
    public async Task<IActionResult> Print(long id, CancellationToken ct)
    {
        var invoice = await invoices.GetAsync(Actor, id, ct);
        if (invoice is null) return NotFound();
        var company = await parameters.GetAsync(Actor, invoice.FechaEmision, ct);
        return View(new InvoicePrintModel { Record = invoice, Company = company });
    }

    [HttpGet("{id:long}/Xml")]
    public async Task<IActionResult> Xml(long id, CancellationToken ct)
        => await invoices.FilesAsync(Actor, id, null, ct) is { Xml: { } xml } files
            ? File(new System.Text.UTF8Encoding(false).GetBytes(xml), "application/xml", files.NombreArchivo + ".xml") : NotFound();

    [HttpGet("{id:long}/Cdr")]
    public async Task<IActionResult> Cdr(long id, CancellationToken ct)
        => await invoices.FilesAsync(Actor, id, null, ct) is { Cdr: { } cdr } files ? File(cdr, "application/zip", "R-" + files.NombreArchivo + ".zip") : NotFound();

    [HttpGet("Referencias")]
    public async Task<IActionResult> References(long clientId, CancellationToken ct)
        => clientId <= 0 ? BadRequest() : Json((await invoices.ReferencesAsync(Actor, clientId, ct)).Select(item => new
        {
            item.Id, label = $"{InvoiceTypes.Short(item.TipoComprobante)} {InvoiceTypes.Number(item.Serie, item.Numero)} · {Display.Date(item.FechaEmision)} · {item.Moneda} {Display.Money(item.Saldo)}",
            serie = item.Serie, moneda = item.Moneda
        }));

    private static byte[]? Version(string? text)
    {
        try { return Convert.FromBase64String(text ?? "") is { Length: 8 } bytes ? bytes : null; }
        catch (FormatException) { return null; }
    }

    private async Task<IActionResult> FormView(InvoiceForm input, CommercialParameters? company, IReadOnlyList<string> errors, CancellationToken ct)
    {
        var date = DateOnly.TryParseExact(input.FechaEmision, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var issued) ? issued : Today;
        try { company ??= await parameters.GetAsync(Actor, date, ct); } catch (CommercialException) { company = new(); }
        if (input.ClienteId > 0 && string.IsNullOrEmpty(input.ClienteLabel)
            && await maintenance.GetAsync(MaintenanceDefinitions.Find("clientes")!, Actor, input.ClienteId.Value, cancellationToken: ct) is { } client)
            input.ClienteLabel = client.Text("Codigo") + " · " + client.Text("Descripcion");
        if (input.Items.Count == 0) input.Items.Add(new());
        IReadOnlyList<InvoiceReference> references = input.ClienteId > 0 && input.TipoComprobante == "07" ? await invoices.ReferencesAsync(Actor, input.ClienteId.Value, ct) : [];
        if (errors.Count > 0) Response.StatusCode = 422;
        return View("Form", new InvoiceFormModel
        {
            Input = input, Company = company, Rate = company.TasaIGV ?? 0.18m, Errors = errors, References = references,
            Catalogs = await maintenance.CatalogsAsync(Actor, ct)
        });
    }
}
