// Firma: FRANCO LARA - 02/12/2026 | Habilita vista previa y descarga de los documentos de Pensiones y devuelve los errores a la confirmación de la entidad.
using GestionServicios.Application.Followup;
using GestionServicios.Application.Maintenance;
using GestionServicios.Web.Services;
using System.ComponentModel.DataAnnotations;
using System.Globalization;
using System.Security.Claims;
using System.Text.Json;
using Microsoft.AspNetCore.Mvc.ViewFeatures;
using GestionServicios.Application.Payroll;
using GestionServicios.Web.Security;
using GestionServicios.Web.ViewModels.Reporting;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Data.SqlClient;

namespace GestionServicios.Web.Controllers;

// Firma: FRANCO LARA - 11/11/2026 | Reportes de obligaciones mensuales y cobertura SCTR.
// Firma: FRANCO LARA - 14/11/2026 | Guarda y descarga el adjunto privado de cada póliza SCTR.
[Authorize(Policy = "perm:OBLIGACIONES.CONSULTAR")]
[Route("Planillas/Obligaciones")]
public sealed class PayrollObligationsController(IPayrollObligationsRepository repository, TimeProvider clock, IDocumentFileStore files) : Controller
{
    private string Actor => User.FindFirstValue(ClaimTypes.NameIdentifier)!;
    private bool CanEdit => User.HasClaim(AccessService.PermissionClaim, "OBLIGACIONES.EDITAR");

    [HttpGet("")]
    public Task<IActionResult> Index(string? month, long? obligationId, CancellationToken ct, bool print = false, string? regime = null, string? entity = null)
        => obligationId.HasValue
            ? Task.FromResult<IActionResult>(RedirectToAction(nameof(ObligationDetails), new { month, obligationId }))
            : ShowAsync(month, null, null, print ? "ListingReport" : "Index", ct, regime, entity);

    [HttpGet("Ficha/{obligationId:long?}")]
    [Authorize(Policy = "perm:OBLIGACIONES.EDITAR")]
    public Task<IActionResult> ObligationDetails(string? month, long? obligationId, CancellationToken ct)
        => ShowAsync(month, obligationId, null, "ObligationDetails", ct);

    [HttpGet("Tasas")]
    [Authorize(Policy = "perm:OBLIGACIONES.EDITAR")]
    public async Task<IActionResult> Rates(string month, CancellationToken ct)
    {
        if (!TryMonth(month, out var period)) return BadRequest();
        var rates = await repository.PensionEstimatesAsync(Actor, period, ct);
        return View(new PensionRatesPage(month, rates));
    }

    [HttpPost("Tasas")]
    [Authorize(Policy = "perm:OBLIGACIONES.EDITAR")]
    public async Task<IActionResult> SaveRate(string month, PensionRateForm input, CancellationToken ct)
    {
        if (!TryMonth(month, out _)) return BadRequest();
        if (!ModelState.IsValid || input.Rate != decimal.Round(input.Rate, 4))
            TempData["ObligationError"] = "Ingresa un porcentaje mayor que cero, hasta 100 y con un máximo de cuatro decimales.";
        else
        {
            try
            {
                await repository.SavePensionRateAsync(Actor, input.Entity, input.Rate, ct);
                TempData["ObligationMessage"] = "Porcentaje guardado.";
            }
            catch (SqlException error) when (error.Number == 50000)
            {
                TempData["ObligationError"] = "No se pudo guardar el porcentaje de la entidad.";
            }
        }
        return RedirectToAction(nameof(Rates), new { month });
    }

    [HttpGet("/Planillas/SCTR")]
    public async Task<IActionResult> Sctr(string? estado, string? trabajador, CancellationToken ct, bool print = false)
    {
        if (!ModelState.IsValid || estado is not (null or "VIGENTE" or "POR_VENCER" or "VENCIDA" or "PROGRAMADA") ||
            trabajador?.Length > 150) return BadRequest("Revisa los filtros de SCTR.");

        if (print && !User.HasClaim(AccessService.PermissionClaim, "REPORTES.IMPRIMIR")) return Forbid();
        var today = TimeZoneInfo.ConvertTime(clock.GetUtcNow(), TimeZoneInfo.FindSystemTimeZoneById("America/Lima"));
        var data = await repository.ObligationsAsync(Actor, new DateOnly(today.Year, today.Month, 1), ct);
        var search = trabajador?.Trim() ?? "";
        var comparer = CultureInfo.GetCultureInfo("es-PE").CompareInfo;
        var policies = data.Polizas.Where(policy =>
            (estado is null || policy.Estado == estado) &&
            (search.Length == 0 || policy.Trabajadores?.Any(worker =>
                comparer.IndexOf(worker.Nombre, search, CompareOptions.IgnoreCase | CompareOptions.IgnoreNonSpace) >= 0) == true))
            .ToArray();
        if (print)
        {
            bool Matches(SctrWorker worker) => search.Length > 0 &&
                comparer.IndexOf(worker.Nombre, search, CompareOptions.IgnoreCase | CompareOptions.IgnoreNonSpace) >= 0;
            return View("ListingReport", new ListingReport("SCTR", [ListingReport.Filter("Estado", estado),
                ListingReport.Filter("Trabajador", search)], policies.Length,
                new(null, ["Aseguradora", "Póliza", "Cobertura", "Desde", "Hasta", "Estado", "Trabajadores"],
                    policies.Select(row => new[] { row.Aseguradora, row.NumeroPoliza, row.Cobertura, ListingReport.Date(row.VigenciaDesde),
                        ListingReport.Date(row.VigenciaHasta), row.Estado.Replace('_', ' '), (row.Trabajadores?.Length ?? 0).ToString() })),
                new("Trabajadores cubiertos", ["Aseguradora", "Póliza", "Código de trabajador", "Trabajador", "Coincide con búsqueda"],
                    policies.SelectMany(row => (row.Trabajadores ?? []).Select(worker => new[] { row.Aseguradora, row.NumeroPoliza,
                        worker.TrabajadorId.ToString(), worker.Nombre, search.Length == 0 ? "" : Matches(worker) ? "Sí" : "No" })))));
        }
        return View(new SctrList(policies, CanEdit, estado, search));
    }

    [HttpGet("/Planillas/SCTR/Ficha/{policyId:long?}")]
    [Authorize(Policy = "perm:OBLIGACIONES.EDITAR")]
    public Task<IActionResult> SctrForm(long? policyId, CancellationToken ct)
        => ShowAsync(null, null, policyId, "SctrForm", ct);

    [HttpPost("/Planillas/SCTR/{policyId:long}/Adjunto")]
    [Authorize(Policy = "perm:OBLIGACIONES.EDITAR")]
    [RequestSizeLimit(18 * 1024 * 1024)]
    public async Task<IActionResult> AttachPolicy(long policyId, long? previousFileId, Guid operationId, IFormFile? attachment, CancellationToken ct)
    {
        if (policyId <= 0 || operationId == Guid.Empty || !ModelState.IsValid) return BadRequest();
        if (attachment is null) return FinishSctr("Selecciona el archivo de la póliza.", true, policyId);

        var today = TimeZoneInfo.ConvertTime(clock.GetUtcNow(), TimeZoneInfo.FindSystemTimeZoneById("America/Lima"));
        var data = await repository.ObligationsAsync(Actor, new DateOnly(today.Year, today.Month, 1), ct);
        var policy = data.Polizas.FirstOrDefault(item => item.PolizaId == policyId);
        if (policy is null) return NotFound();
        if (policy.ArchivoId != previousFileId)
            return FinishSctr("El adjunto cambió. Revisa el archivo actual antes de reemplazarlo.", true, policyId);

        try
        {
            var folder = DocumentUploadRules.Folder("SCTR", policyId.ToString(CultureInfo.InvariantCulture));
            var file = await files.SaveAsync(attachment, new DocumentKind("sctr", "SCTR", "Póliza SCTR", "OBLIGACIONES"),
                operationId, ct, folder);
            await repository.AttachPolicyAsync(Actor, policyId, previousFileId, file, ct);
            TempData["ObligationMessage"] = "Adjunto de la póliza guardado.";
            return RedirectToAction(nameof(SctrForm), new { policyId });
        }
        catch (MaintenanceException error) { return FinishSctr(error.Message, true, policyId); }
        catch (SqlException error) when (error.Number is 50000 or 2601 or 2627)
        {
            return FinishSctr("No se pudo vincular el adjunto. Revisa la póliza antes de reintentar.", true, policyId);
        }
    }

    [HttpGet("/Planillas/SCTR/{policyId:long}/Adjunto")]
    public async Task<IActionResult> DownloadPolicy(long policyId, CancellationToken ct)
    {
        if (policyId <= 0) return BadRequest();
        try
        {
            var file = await repository.PolicyAttachmentAsync(Actor, policyId, ct);
            if (file is null) return NotFound();
            var bytes = await files.ReadAsync(file, ct);
            if (bytes is null) return NotFound("El archivo no está disponible.");
            Response.Headers["X-Content-Type-Options"] = "nosniff";
            Response.Headers["Cache-Control"] = "private, no-store";
            Response.Headers["Content-Security-Policy"] = "sandbox; default-src 'none'; frame-ancestors 'self'";
            return File(bytes, file.TipoContenido, file.NombreOriginal);
        }
        catch (MaintenanceException error) { return Conflict(error.Message); }
    }

    private async Task<IActionResult> ShowAsync(string? month, long? obligationId, long? policyId, string view, CancellationToken ct, string? regime = null, string? entity = null)
    {
        var today = TimeZoneInfo.ConvertTime(clock.GetUtcNow(), TimeZoneInfo.FindSystemTimeZoneById("America/Lima"));
        var period = new DateOnly(today.Year, today.Month, 1);
        if (!ModelState.IsValid || month is not null && !TryMonth(month, out period)) return BadRequest();
        if (!CanEdit && (obligationId.HasValue || policyId.HasValue)) return Forbid();

        regime = regime?.Trim().ToUpperInvariant();
        entity = regime == "AFP" ? entity?.Trim() : null;
        if (regime is not (null or "" or "AFP" or "ONP") || entity?.Length > 120) return BadRequest();
        if (view == "ListingReport" && !User.HasClaim(AccessService.PermissionClaim, "REPORTES.IMPRIMIR")) return Forbid();
        var data = await repository.ObligationsAsync(Actor, period, ct);
        var pensionView = view is "Index" or "ListingReport";
        bool Matches(string type, string name) =>
            (string.IsNullOrEmpty(regime) || type == regime) &&
            (string.IsNullOrEmpty(entity) || string.Equals(name, entity, StringComparison.OrdinalIgnoreCase));
        var estimates = pensionView || view == "ObligationDetails"
            ? await repository.PensionEstimatesAsync(Actor, period, ct, includeWorkers: true) : [];
        var eligibleEstimates = pensionView
            ? estimates.Where(item => item.Trabajadores is { Length: > 0 }).ToArray() : estimates;
        var filteredEstimates = eligibleEstimates.Where(item => Matches(item.Regimen, item.Entidad)).ToArray();

        var periodStatus = data.Obligaciones.Length > 0 && data.Obligaciones.All(item => item.FechaPago is not null)
            ? "PAGADA" : data.Obligaciones.Any(item => item.FechaPago is not null) ? "PAGO PARCIAL" : "PENDIENTE";
        if (pensionView)
            data = data with { Obligaciones = data.Obligaciones.Where(row => Matches(row.Tipo, row.Entidad)).ToArray() };
        if (view == "ListingReport")
        {
            var rows = data.Obligaciones;
            return View(view, new ListingReport("Pensiones AFP y ONP",
                [ListingReport.Filter("Mes", period.ToString("MMMM yyyy", CultureInfo.GetCultureInfo("es-PE"))),
                    ListingReport.Filter("N.º de planificación", data.PlanId?.ToString("D6") ?? "Sin guardar"),
                    ListingReport.Filter("Régimen", string.IsNullOrEmpty(regime) ? "AFP y ONP" : regime),
                    ListingReport.Filter("Administradora", string.IsNullOrEmpty(entity) ? "Todas" : entity)], rows.Length,
                new(null, ["Tipo", "Entidad", "Vencimiento", "Importe (PEN)", "Estado", "Fecha de pago", "Referencia de pago", "Observación", "Detalle del pago"],
                    rows.Select(row => new[] { row.Tipo, row.Entidad, ListingReport.Date(row.Vencimiento), ListingReport.Money(row.Importe),
                        row.Estado.Replace('_', ' '), ListingReport.Date(row.FechaPago), row.ReferenciaPago ?? "", row.ObservacionPago ?? "",
                        row.FechaPago is null ? "—" : row.AportesCuadrados() ? "Guardado" : "Sin detalle verificable" })),
                new("Totales", ["Moneda", "Pendiente", "Pagado", "Total"],
                    new[] { new[] { "PEN", ListingReport.Money(rows.Where(row => row.FechaPago is null).Sum(row => row.Importe)),
                        ListingReport.Money(rows.Where(row => row.FechaPago is not null).Sum(row => row.Importe)),
                        ListingReport.Money(rows.Sum(row => row.Importe)) } }),
                new("Detalle por trabajador", CanEdit
                        ? ["Régimen", "Entidad", "Documento", "Trabajador", "Base (PEN)", "Aporte (PEN)"]
                        : ["Régimen", "Entidad", "Documento", "Trabajador"],
                    rows.SelectMany(item => (item.FechaPago is not null ? (item.AportesCuadrados() ? item.Aportes! : []) :
                        item.Aportes ?? filteredEstimates.FirstOrDefault(estimate => estimate.Regimen == item.Tipo &&
                            string.Equals(estimate.Entidad, item.Entidad, StringComparison.OrdinalIgnoreCase))?.Trabajadores ?? [])
                        .Select(worker => new[]
                    { item.Tipo, item.Entidad, worker.Documento, worker.Nombre, ListingReport.Money(worker.SueldoMensual),
                        ListingReport.Money(worker.Estimado) }.Take(CanEdit ? 6 : 4).ToArray())))));
        }
        var obligation = data.Obligaciones.FirstOrDefault(item => item.ObligacionId == obligationId);
        var policy = data.Polizas.FirstOrDefault(item => item.PolizaId == policyId);
        if (obligationId.HasValue && obligation is null || policyId.HasValue && policy is null) return NotFound();
        if (view == "ObligationDetails" && obligation?.FechaPago is not null)
            return RedirectToAction(nameof(Index), new { month });
        return View(view, new PayrollObligationsPage(data, period.ToString("yyyy-MM", CultureInfo.InvariantCulture),
            obligation, policy, CanEdit, filteredEstimates, regime, entity,
            eligibleEstimates.Where(item => item.Regimen == "AFP").Select(item => item.Entidad).ToArray(), periodStatus,
            eligibleEstimates.Select(item => item.Regimen).Distinct().ToArray()));
    }

    [HttpPost("GuardarPlanificacion")]
    [Authorize(Policy = "perm:OBLIGACIONES.EDITAR")]
    public async Task<IActionResult> SavePensionPlan(string month, List<PensionPlanningInput> rows,
        string? regime, string? entity, CancellationToken ct)
    {
        if (!TryMonth(month, out var period)) return BadRequest();
        var selected = rows.Where(row => row.Include).ToArray();
        if (!ModelState.IsValid || selected.Length is < 1 or > 100)
            return PaymentResult(month, regime, entity, "Selecciona las entidades y revisa sus importes y vencimientos.", true);

        var lines = new List<PensionPlanLine>(selected.Length);
        foreach (var row in selected)
        {
            if (row.Id < 0 || !TryVersion(row.Id, row.Version, out var version) ||
                row.Type is not ("AFP" or "ONP") || string.IsNullOrWhiteSpace(row.Entity) || row.Entity.Length > 120 ||
                row.Aportes.Count == 0 || row.Aportes.Any(item => string.IsNullOrWhiteSpace(item.Documento) ||
                    item.Documento.Length > 40 || item.Aporte is null or < 0 or > 9999999999999999.99m ||
                    item.Aporte != decimal.Round(item.Aporte.Value, 2)) || row.Due is not DateOnly due)
                return PaymentResult(month, regime, entity, "Completa un importe positivo y el vencimiento de cada entidad seleccionada.", true);

            var contributions = row.Aportes.Select(item => new PensionWorkerContribution(item.Documento!, item.Aporte!.Value)).ToArray();
            if (contributions.Select(item => item.Documento).Distinct(StringComparer.OrdinalIgnoreCase).Count() != contributions.Length ||
                contributions.Sum(item => item.Aporte) is <= 0 or > 9999999999999999.99m)
                return PaymentResult(month, regime, entity, "Revisa los aportes y el total de cada entidad seleccionada.", true);
            lines.Add(new PensionPlanLine(row.Id, row.Id == 0 ? null : Convert.ToHexString(version),
                row.Type, row.Entity.Trim(), 0, due, contributions));
        }

        try
        {
            await repository.SavePensionPlanAsync(Actor, period, lines, ct);
            return PaymentResult(month, regime, entity, "Planificación guardada.");
        }
        catch (SqlException error) when (error.Number is 50000 or 2601 or 2627)
        {
            return PaymentResult(month, regime, entity, "No se pudo guardar la planificación. Vuelve a cargar el mes y revisa las entidades.", true);
        }
    }

    [HttpPost("AFP-ONP")]
    [Authorize(Policy = "perm:OBLIGACIONES.EDITAR")]
    public async Task<IActionResult> SaveObligation(string month, ObligationForm input, CancellationToken ct)
    {
        if (!TryMonth(month, out var period) || !TryVersion(input.Id, input.Version, out var version)) return BadRequest();
        if (!ModelState.IsValid || input.Amount != decimal.Round(input.Amount, 2))
            return Finish(month, "Revisa la entidad, el importe y el vencimiento.", true, obligationId: input.Id);

        try
        {
            await repository.SaveObligationAsync(Actor, new(input.Id, input.Type, input.Entity, period,
                input.Amount, input.Due!.Value, null, null, version, ""), ct, preservePayment: true);
            return Finish(month, "Obligación guardada.");
        }
        catch (SqlException error) when (error.Number is 50000 or 2601 or 2627)
        {
            return Finish(month, error.Number == 50000
                ? "No se pudo guardar la obligación. Revisa los datos y vuelve a abrir el registro."
                : "Ya existe una obligación para esa entidad, tipo y mes.", true, obligationId: input.Id);
        }
    }

    [HttpPost("{id:long}/ConfirmarPago")]
    [Authorize(Policy = "perm:OBLIGACIONES.EDITAR")]
    public async Task<IActionResult> ConfirmPayment(long id, string month, PaymentConfirmationForm input, CancellationToken ct, string? regime = null, string? entity = null)
    {
        if (id <= 0 || !TryMonth(month, out var period)) return BadRequest();
        IActionResult RejectPayment(string message)
        {
            input.RememberError(TempData, message, id);
            return RedirectToAction(nameof(Index), new { month, regime, entity });
        }

        var validation = input.Validate(PaymentConfirmationForm.Today(clock));
        if (!TryVersion(id, input.Version, out var version))
            return RejectPayment("Vuelve a abrir la obligación guardada antes de confirmar.");
        if (validation is not null || !ModelState.IsValid)
            return RejectPayment(validation ?? "Revisa los datos de la confirmación de pago.");

        var data = await repository.ObligationsAsync(Actor, period, ct);
        var obligation = data.Obligaciones.FirstOrDefault(row => row.ObligacionId == id);
        if (obligation is null) return NotFound();
        if (obligation.FechaPago.HasValue)
            return RejectPayment("La obligación ya está pagada.");
        if (!obligation.VersionFila.AsSpan().SequenceEqual(version))
            return RejectPayment("La obligación cambió. Revisa el importe antes de confirmar.");

        try
        {
            if (!obligation.AportesCuadrados())
                return RejectPayment("Guarda los aportes de los trabajadores y verifica el total antes de confirmar.");
            var kind = new DocumentKind("pago-pensiones", "PAGOPENSIONES", "Pago de pensiones", "OBLIGACIONES");
            var folder = DocumentUploadRules.Folder(kind.Code, id.ToString(CultureInfo.InvariantCulture));
            var evidence = await PayPlanningController.SavePaymentEvidenceAsync(input, kind, folder, files, ct);
            await repository.SaveObligationAsync(Actor, obligation with
            {
                FechaPago = input.Date,
                ReferenciaPago = input.Reference.Trim(),
                ObservacionPago = evidence.Observation,
                AdjuntosPago = evidence.Attachments
            }, ct);
            return PaymentResult(month, regime, entity, "Pago de la obligación confirmado.");
        }
        catch (MaintenanceException error)
        {
            return RejectPayment(error.Message);
        }
        catch (SqlException error) when (error.Number == 50000)
        {
            return RejectPayment("No se pudo confirmar el pago. Revisa si la obligación cambió.");
        }
    }

    [HttpGet("{id:long}/DocumentoPago")]
    public async Task<IActionResult> PaymentDocument(long id, string month, int index, CancellationToken ct, bool download = true)
    {
        if (id <= 0 || !TryMonth(month, out var period)) return BadRequest();
        var data = await repository.ObligationsAsync(Actor, period, ct);
        var row = data.Obligaciones.FirstOrDefault(item => item.ObligacionId == id && item.FechaPago is not null);
        if (row?.AdjuntosPago is not { } documents || index < 0 || index >= documents.Length)
            return NotFound();

        var document = documents[index];
        try
        {
            var bytes = await files.ReadAsync(document, ct);
            return bytes is null ? NotFound() : PayPlanningController.PaymentEvidenceFile(Response, document, bytes, download);
        }
        catch (MaintenanceException error)
        {
            return StatusCode(StatusCodes.Status503ServiceUnavailable, error.Message);
        }
    }

    private RedirectToActionResult PaymentResult(string month, string? regime, string? entity, string message, bool error = false)
    {
        TempData[error ? "ObligationError" : "ObligationMessage"] = message;
        return RedirectToAction(nameof(Index), new { month, regime, entity });
    }

    [HttpPost("/Planillas/SCTR")]
    [Authorize(Policy = "perm:OBLIGACIONES.EDITAR")]
    public async Task<IActionResult> SavePolicy(PolicyForm input, CancellationToken ct)
    {
        if (!TryVersion(input.Id, input.Version, out var version)) return BadRequest();
        if (!ModelState.IsValid || input.To < input.From || input.WorkerIds.Length == 0 || input.WorkerIds.Any(id => id <= 0))
            return FinishSctr("Revisa la cobertura, la vigencia y selecciona al menos un trabajador.", true, input.Id);

        try
        {
            var workers = input.WorkerIds.Distinct().Select(id => new SctrWorker(id, "")).ToArray();
            var policyId = await repository.SavePolicyAsync(Actor,
                new(input.Id, input.Insurer, input.Number, input.Coverage, input.From!.Value, input.To!.Value,
                    version, "", workers), ct);
            if (input.Id > 0) return FinishSctr("Póliza guardada.");
            TempData["ObligationMessage"] = "Póliza guardada. Puedes adjuntar el archivo en esta ficha.";
            return RedirectToAction(nameof(SctrForm), new { policyId });
        }
        catch (SqlException error) when (error.Number is 50000 or 2601 or 2627)
        {
            return FinishSctr("No se pudo guardar la póliza. Revisa los trabajadores y la vigencia.", true, input.Id);
        }
    }

    private RedirectToActionResult FinishSctr(string message, bool error = false, long policyId = 0)
    {
        TempData[error ? "ObligationError" : "ObligationMessage"] = message;
        return error
            ? RedirectToAction(nameof(SctrForm), new { policyId = policyId == 0 ? (long?)null : policyId })
            : RedirectToAction(nameof(Sctr));
    }

    private RedirectToActionResult Finish(string month, string message, bool error = false, long obligationId = 0)
    {
        TempData[error ? "ObligationError" : "ObligationMessage"] = message;
        return error
            ? RedirectToAction(nameof(ObligationDetails), new { month, obligationId = obligationId == 0 ? (long?)null : obligationId })
            : RedirectToAction(nameof(Index), new { month });
    }

    private static bool TryVersion(long id, string? text, out byte[] version)
    {
        version = [];
        if (id <= 0) return id == 0;
        try { version = Convert.FromBase64String(text ?? ""); }
        catch (FormatException) { return false; }
        return version.Length == 8;
    }

    private static bool TryMonth(string? month, out DateOnly result)
        => DateOnly.TryParseExact(month + "-01", "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out result);
}

public sealed record SctrList(SctrPolicy[] Policies, bool CanEdit, string? Status, string Worker);

public sealed record PayrollObligationsPage(PayrollObligations Data, string Month,
    PayrollObligation? Obligation, SctrPolicy? Policy, bool CanEdit, IReadOnlyList<PensionEstimate> Estimates, string? Regime = null, string? Entity = null,
    IReadOnlyList<string>? AfpEntities = null, string PeriodStatus = "PENDIENTE", IReadOnlyList<string>? Regimes = null);

public sealed record PensionRatesPage(string Month, IReadOnlyList<PensionEstimate> Rates);

public sealed class PensionRateForm
{
    [Required, StringLength(100)] public string Entity { get; set; } = "";
    [Range(typeof(decimal), "0.0001", "100")] public decimal Rate { get; set; }
}

public sealed class PensionPlanningInput
{
    public bool Include { get; set; }
    public long Id { get; set; }
    public string? Version { get; set; }
    public string? Type { get; set; }
    public string? Entity { get; set; }
    public List<PensionContributionInput> Aportes { get; set; } = [];
    public DateOnly? Due { get; set; }
}

public sealed class PensionContributionInput
{
    public string? Documento { get; set; }
    public decimal? Aporte { get; set; }
}

public sealed class ObligationForm
{
    public long Id { get; set; }
    public string? Version { get; set; }
    [Required, RegularExpression("AFP|ONP")] public string Type { get; set; } = "";
    [Required, StringLength(120)] public string Entity { get; set; } = "";
    [Range(typeof(decimal), "0.01", "9999999999999999.99")] public decimal Amount { get; set; }
    [Required] public DateOnly? Due { get; set; }
}

public sealed class PolicyForm
{
    public long Id { get; set; }
    public string? Version { get; set; }
    [Required, StringLength(120)] public string Insurer { get; set; } = "";
    [Required, StringLength(80)] public string Number { get; set; } = "";
    [Required, RegularExpression("SALUD|PENSION")] public string Coverage { get; set; } = "";
    [Required] public DateOnly? From { get; set; }
    [Required] public DateOnly? To { get; set; }
    public long[] WorkerIds { get; set; } = [];
}


public sealed class PaymentConfirmationForm
{
    [Required] public string Version { get; set; } = "";
    [Required] public DateOnly? Date { get; set; }
    [Required, StringLength(100)] public string Reference { get; set; } = "";
    [StringLength(1000)] public string? Observation { get; set; }
    public List<IFormFile> Attachments { get; set; } = [];

    internal static DateOnly Today(TimeProvider clock) => DateOnly.FromDateTime(
        TimeZoneInfo.ConvertTime(clock.GetUtcNow(), TimeZoneInfo.FindSystemTimeZoneById("America/Lima")).DateTime);

    internal string? Validate(DateOnly today, DateOnly? firstDate = null)
    {
        if (Date is not DateOnly date) return "Ingresa una fecha de pago válida.";
        if (firstDate is { } minimum && date < minimum)
            return $"Para este período, la fecha de pago debe ser a partir del {minimum:dd/MM/yyyy}.";
        if (date > today) return $"La fecha de pago no puede ser posterior al {today:dd/MM/yyyy}.";
        if (string.IsNullOrWhiteSpace(Reference) || Reference.Length > 100)
            return "Ingresa el número de operación (hasta 100 caracteres).";
        if (Observation?.Length > 1000) return "La observación debe tener hasta 1000 caracteres.";
        return null;
    }

    internal void RememberError(ITempDataDictionary tempData, string message, long? obligationId = null)
    {
        var error = new PaymentConfirmationError(message, Date, Reference?.Length <= 100 ? Reference : null,
            Observation?.Length <= 1000 ? Observation : null, Attachments.Count > 0, obligationId);
        tempData[PaymentConfirmationError.TempDataKey] = JsonSerializer.Serialize(error);
    }
}

public sealed record PaymentConfirmationError(string Message, DateOnly? Date, string? Reference,
    string? Observation, bool HadAttachments, long? ObligationId)
{
    internal const string TempDataKey = "PaymentConfirmationError";

    public static PaymentConfirmationError? Read(ITempDataDictionary tempData) =>
        tempData[TempDataKey] is string json ? JsonSerializer.Deserialize<PaymentConfirmationError>(json) : null;
}

public sealed record PaymentConfirmationFields(string Id, PaymentConfirmationError? Error, DateOnly? FirstDate = null);
