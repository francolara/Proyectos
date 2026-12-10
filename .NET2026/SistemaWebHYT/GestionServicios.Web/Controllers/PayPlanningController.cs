// Firma: FRANCO LARA | Create date: 10/12/2026 | Genera el TXT con los abonos marcados y valida los datos de la constancia individual de remuneración. Entrega los errores de exportación al diálogo de descarga.
// Firma: FRANCO LARA - 02/12/2026 | Sirve los documentos privados de pagos en vista previa o descarga explícita y devuelve los errores a la confirmación de pago.
using System.ComponentModel.DataAnnotations;
using System.Globalization;
using System.Security.Claims;
using GestionServicios.Application.Budgets;
using GestionServicios.Application.Payroll;
using GestionServicios.Application.Followup;
using GestionServicios.Application.Maintenance;
using GestionServicios.Web.Services;
using GestionServicios.Web.Security;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Data.SqlClient;
using Microsoft.Net.Http.Headers;

namespace GestionServicios.Web.Controllers;

[Authorize(Policy = "perm:PAGOS_PERSONAL.CONSULTAR")]
[Route("Planillas/PlanificacionPagos")]
[ResponseCache(NoStore = true, Location = ResponseCacheLocation.None)]
public sealed class PayPlanningController(IPayPlanningRepository repository, IBudgetRepository budgets, TimeProvider clock, IDocumentFileStore files) : Controller
{
    private string Actor => User.FindFirstValue(ClaimTypes.NameIdentifier)!;
    private bool CanEdit => User.HasClaim(AccessService.PermissionClaim, "PAGOS_PERSONAL.EDITAR");

    // Firma: FRANCO LARA - 11/11/2026 | Carga la quincena actual por defecto en Planificación de Planilla.
    // Firma: FRANCO LARA | Create date: 09/12/2026 | Abre la semana actual por defecto en Planificación de Planilla.
    [HttpGet("")]
    public async Task<IActionResult> Index(string frequency = "SEMANAL", DateOnly? from = null,
        string? month = null, int? half = null, CancellationToken ct = default, int? year = null, int? semester = null)
    {
        var now = TimeZoneInfo.ConvertTime(clock.GetUtcNow(), TimeZoneInfo.FindSystemTimeZoneById("America/Lima"));
        var today = DateOnly.FromDateTime(now.DateTime);
        if (!ModelState.IsValid || !ValidFrequency(frequency) || from > new DateOnly(9999, 12, 24)) return BadRequest();

        if (IsBenefit(frequency) && (year.HasValue || semester.HasValue))
        {
            if (year is not (>= 2 and <= 9998) || semester is not (1 or 2)) return BadRequest();
            from = frequency == "CTS"
                ? semester == 1 ? new DateOnly(year.Value - 1, 11, 1) : new DateOnly(year.Value, 5, 1)
                : new DateOnly(year.Value, semester == 1 ? 1 : 7, 1);
        }

        var defaultDate = frequency == "CTS" && today.Month is 5 or 11 ? today.AddMonths(-1) : today;
        var period = Start(frequency, from ?? defaultDate);
        if (frequency == "QUINCENAL" && (month is not null || half.HasValue))
        {
            if (half is not (1 or 2) || !DateOnly.TryParseExact(month + "-01", "yyyy-MM-dd",
                    CultureInfo.InvariantCulture, DateTimeStyles.None, out var monthStart))
                return BadRequest();
            period = half == 1 ? monthStart : monthStart.AddDays(15);
        }
        var plan = await repository.PlanAsync(Actor, frequency, period, ct);
        return View(PlanningView(frequency), new PayPlanningPage(plan, CanEdit && plan.FechaPago is null));
    }

    [HttpGet("BuscarPresupuestos")]
    [Authorize(Policy = "perm:PAGOS_PERSONAL.EDITAR")]
    [Authorize(Policy = "perm:PRESUPUESTOS.CONSULTAR")]
    public async Task<IActionResult> SearchBudgets(string? search, int page = 1, CancellationToken ct = default)
    {
        if (page < 1 || page > 100000000 || search?.Length > 180 || !ModelState.IsValid) return BadRequest();

        var results = await budgets.ListAsync(Actor, new DateTimeOffset(1900, 1, 1, 0, 0, 0, TimeSpan.Zero),
            clock.GetUtcNow().AddDays(1), search?.Trim(), page, null, ct);
        return PartialView("_BudgetResults", results);
    }

    [HttpPost("")]
    [Authorize(Policy = "perm:PAGOS_PERSONAL.EDITAR")]
    public async Task<IActionResult> Save(PayPlanForm input, CancellationToken ct)
    {
        if (!ValidFrequency(input.Frequency) || input.From is not DateOnly from
            || from > new DateOnly(9999, 12, 24) || Start(input.Frequency, from) != from)
            return BadRequest();

        byte[]? version = null;
        if (!string.IsNullOrEmpty(input.Version))
        {
            try { version = Convert.FromBase64String(input.Version); }
            catch (FormatException) { return BadRequest(); }
            if (version.Length != 8) return BadRequest();
        }

        foreach (var line in input.Lines)
        {
            if (!line.AjustesDetallados && line.Ajustes is null) continue;
            line.Ajustes ??= [];
            if (!ValidAmount(line.Base) || line.Ajustes.Length > 250 || !line.Ajustes.All(ValidAdjustment))
            {
                ModelState.AddModelError("", "Revisa la fecha, el concepto y el importe de cada ajuste.");
                continue;
            }
            line.Ajustes = line.Ajustes.Select(adjustment => adjustment.Porcentaje is decimal rate
                ? adjustment with { Importe = BudgetAmounts.Round((adjustment.BasePorcentaje ?? line.Base) * rate / 100) }
                : adjustment).ToArray();
            line.MinutosExtra = line.Ajustes.Sum(adjustment => adjustment.Horas) * 60;
            line.ImporteExtra = line.Ajustes.Where(adjustment => adjustment.Tipo is "EXTRA" or "ABONO").Sum(adjustment => adjustment.Importe);
            line.Descuento = line.Ajustes.Where(adjustment => adjustment.Tipo == "DESCUENTO").Sum(adjustment => adjustment.Importe);
        }

        if (ModelState.IsValid && input.Lines.Count > 0 && input.Lines.All(ValidLine)
            && input.Lines.Select(line => line.TrabajadorId).Distinct().Count() == input.Lines.Count)
        {
            try
            {
                await repository.SavePlanAsync(Actor, input.Frequency, from, version, input.Lines, ct);
                TempData["PayPlanSaved"] = "Planificación guardada.";
                return RedirectToAction(nameof(Index), new { frequency = input.Frequency, from = from.ToString("yyyy-MM-dd") });
            }
            catch (SqlException error) when (error.Number is 50000 or 2601 or 2627)
            {
                ModelState.AddModelError("", "No se pudo guardar la planificación. Revisa si el período o el personal cambió.");
            }
        }
        else
        {
            ModelState.AddModelError("", "Revisa los importes. El descuento debe ser menor o igual al importe base más los abonos.");
        }

        var plan = await repository.PlanAsync(Actor, input.Frequency, from, ct);
        Response.StatusCode = StatusCodes.Status422UnprocessableEntity;
        var submitted = input.Lines.GroupBy(line => line.TrabajadorId).ToDictionary(group => group.Key, group => group.First());
        if (plan.FechaPago is null && plan.VersionFila.AsSpan().SequenceEqual(version))
        {
            plan = plan with { Filas = plan.Filas.Select(row => submitted.TryGetValue(row.TrabajadorId, out var line)
                ? row with { Base = line.Base, MinutosExtra = line.MinutosExtra, ImporteExtra = line.ImporteExtra,
                    Descuento = line.Descuento, Ajustes = line.Ajustes, Incluido = line.Incluido }
                : row).ToArray() };
        }
        return View(PlanningView(plan.Frecuencia), new PayPlanningPage(plan, CanEdit && plan.FechaPago is null));
    }

    [HttpPost("ConfirmarPago")]
    [Authorize(Policy = "perm:PAGOS_PERSONAL.EDITAR")]
    public async Task<IActionResult> ConfirmPayment(string frequency, DateOnly from, PaymentConfirmationForm input, CancellationToken ct)
    {
        if (!ValidFrequency(frequency) || from > new DateOnly(9999, 12, 24) || Start(frequency, from) != from)
            return BadRequest();

        byte[] version;
        try { version = Convert.FromBase64String(input.Version ?? ""); }
        catch (FormatException) { return BadRequest(); }
        var today = PaymentConfirmationForm.Today(clock);
        var validation = input.Validate(today, FirstPaymentDate(frequency, from));
        if (version.Length != 8)
            input.RememberError(TempData, "Vuelve a abrir la planificación guardada antes de confirmar.");
        else if (validation is not null || !ModelState.IsValid)
            input.RememberError(TempData, validation ?? "Revisa los datos de la confirmación de pago.");
        else
        {
            try
            {
                PaymentEvidence? evidence = null;
                if (input.Attachments.Count > 0 || !string.IsNullOrWhiteSpace(input.Observation))
                {
                    var plan = await repository.PlanAsync(Actor, frequency, from, ct);
                    if (plan.PlanId is not long planId || plan.FechaPago is not null ||
                        plan.VersionFila is null || !plan.VersionFila.AsSpan().SequenceEqual(version))
                        throw new MaintenanceException("Vuelve a abrir la planificación guardada antes de confirmar.");

                    var code = frequency switch { "CTS" => "PAGOCTS", "GRATIF" => "PAGOGRATIFICACION", _ => "PAGOPLANILLA" };
                    var kind = new DocumentKind("pago-personal", code, "Pago de personal", "PAGOS_PERSONAL");
                    var folder = DocumentUploadRules.Folder(kind.Code, planId.ToString(CultureInfo.InvariantCulture));
                    evidence = await SavePaymentEvidenceAsync(input, kind, folder, files, ct);
                }
                await repository.ConfirmPlanAsync(Actor, frequency, from, version, input.Date!.Value, input.Reference.Trim(), ct, evidence);
                TempData["PayPlanSaved"] = "Pago confirmado. La planificación quedó cerrada.";
            }
            catch (MaintenanceException error)
            {
                input.RememberError(TempData, error.Message);
            }
            catch (SqlException error) when (error.Number is 50000 or 266 or 2601 or 2627)
            {
                input.RememberError(TempData, error.Errors.Cast<SqlError>().FirstOrDefault(item => item.Number == 50000)?.Message
                    ?? "No se pudo confirmar el pago. Revisa el período y los movimientos registrados.");
            }
        }
        return RedirectToAction(nameof(Index), new { frequency, from = from.ToString("yyyy-MM-dd") });
    }

    [HttpGet("{planId:long}/ConstanciaAbono/{workerId:long}")]
    public async Task<IActionResult> PrintReceipt(long planId, long workerId, CancellationToken ct)
    {
        if (planId <= 0 || workerId <= 0) return NotFound();

        var receipt = await repository.ReceiptAsync(Actor, planId, workerId, ct);
        if (receipt is null) return NotFound();

        var missing = new List<string>();
        if (!receipt.Pagado) missing.Add("Pago confirmado para el trabajador");
        if (receipt.FechaPago is null) missing.Add("Fecha de pago");
        if (receipt.Importe <= 0) missing.Add("Importe mayor que cero");
        if (string.IsNullOrWhiteSpace(receipt.Moneda)) missing.Add("Moneda del pago");
        if (string.IsNullOrWhiteSpace(receipt.Trabajador)) missing.Add("Nombre del trabajador");
        if (receipt.CuentaUltimos4 is not { Length: 4 } digits || !digits.All(char.IsAsciiDigit))
            missing.Add("Número de cuenta de abono verificable");
        if (string.IsNullOrWhiteSpace(receipt.Operacion)) missing.Add("Número de operación bancaria");
        if (string.IsNullOrWhiteSpace(receipt.RazonSocial)) missing.Add("Razón social de la empresa");
        if (string.IsNullOrWhiteSpace(receipt.Ruc)) missing.Add("RUC de la empresa");

        var issued = TimeZoneInfo.ConvertTime(clock.GetUtcNow(), TimeZoneInfo.FindSystemTimeZoneById("America/Lima"));
        Response.Headers.CacheControl = "private, no-store";
        Response.Headers["Referrer-Policy"] = "no-referrer";
        if (missing.Count > 0) Response.StatusCode = StatusCodes.Status422UnprocessableEntity;
        return View("Receipt", new PayPlanReceiptPage(receipt, planId, DateOnly.FromDateTime(issued.DateTime), missing));
    }

    [HttpGet("DocumentoPago")]
    public async Task<IActionResult> PaymentDocument(string frequency, DateOnly from, int index, CancellationToken ct, bool download = true)
    {
        if (!ValidFrequency(frequency) || from > new DateOnly(9999, 12, 24) || Start(frequency, from) != from)
            return BadRequest();

        var plan = await repository.PlanAsync(Actor, frequency, from, ct);
        if (plan.FechaPago is null || plan.AdjuntosPago is null || index < 0 || index >= plan.AdjuntosPago.Length)
            return NotFound();

        var document = plan.AdjuntosPago[index];
        try
        {
            var content = await files.ReadAsync(document, ct);
            return content is null ? NotFound() : PaymentEvidenceFile(Response, document, content, download);
        }
        catch (MaintenanceException error)
        {
            return StatusCode(StatusCodes.Status503ServiceUnavailable, error.Message);
        }
    }

    internal static IActionResult PaymentEvidenceFile(HttpResponse response, DocumentAttachment document, byte[] content, bool download)
    {
        if (!download && document.TipoContenido is not ("application/pdf" or "image/png" or "image/jpeg"))
            return new NotFoundResult();

        response.Headers.CacheControl = "private, no-store";
        response.Headers["X-Content-Type-Options"] = "nosniff";

        if (download)
            return new FileContentResult(content, document.TipoContenido) { FileDownloadName = document.NombreOriginal };

        var disposition = new ContentDispositionHeaderValue("inline");
        disposition.SetHttpFileName(document.NombreOriginal);
        response.Headers.ContentDisposition = disposition.ToString();
        response.Headers["Content-Security-Policy"] = "default-src 'none'; frame-ancestors 'none'";
        return new FileContentResult(content, document.TipoContenido) { EnableRangeProcessing = true };
    }

    internal static async Task<PaymentEvidence> SavePaymentEvidenceAsync(PaymentConfirmationForm input,
        DocumentKind kind, string folder, IDocumentFileStore files, CancellationToken ct)
    {
        if (input.Attachments.Sum(file => file.Length) > DocumentUploadRules.MaximumSize)
            throw new MaintenanceException("Los documentos del pago no deben superar 15 MB en total.");

        var uploads = input.Attachments.Select(file => (File: file, Operation: Guid.NewGuid())).ToArray();
        foreach (var upload in uploads)
            await DocumentUploadRules.ValidateAsync(upload.File, kind, upload.Operation, ct, folder);

        var attachments = new List<DocumentAttachment>(uploads.Length);
        foreach (var upload in uploads)
            attachments.Add(await files.SaveAsync(upload.File, kind, upload.Operation, ct, folder));

        return new PaymentEvidence(input.Observation?.Trim(), attachments.ToArray());
    }

    [HttpPost("Telecredito")]
    [Authorize(Policy = "perm:PAGOS_PERSONAL.EDITAR")]
    [Authorize(Policy = "perm:TRABAJADORES.CUENTA")]
    public async Task<IActionResult> ExportTelecredit(TelecreditExportForm input, [FromServices] ITelecreditRepository telecredit,
        CancellationToken ct)
    {
        if (!ValidFrequency(input.Frequency) || input.From > new DateOnly(9999, 12, 24)
            || Start(input.Frequency, input.From) != input.From || input.PlanId <= 0
            || (IsBenefit(input.Frequency) ? input.Kind != input.Frequency : input.Kind is not ("PLANILLA" or "EXTERNO")))
            return BadRequest();

        byte[] version;
        try { version = Convert.FromBase64String(input.Version ?? ""); }
        catch (FormatException) { return BadRequest(); }
        if (version.Length != 8) return BadRequest();

        IReadOnlyList<string> errors;
        if (!ModelState.IsValid || input.ProcessDate is not DateOnly processDate)
        {
            errors = ["Completa la fecha de proceso y la referencia del lote."];
        }
        else if (!IsBenefit(input.Kind) && input.SelectedWorkerIds.Length == 0)
        {
            errors = ["Selecciona al menos un trabajador para generar el TXT."];
        }
        else
        {
            var today = DateOnly.FromDateTime(TimeZoneInfo.ConvertTime(clock.GetUtcNow(),
                TimeZoneInfo.FindSystemTimeZoneById("America/Lima")).DateTime);
            try
            {
                if (IsBenefit(input.Kind))
                {
                    var saved = await repository.PlanAsync(Actor, input.Frequency, input.From, ct);
                    if (saved.PlanId != input.PlanId || saved.FechaPago is not null || saved.PorIncorporar ||
                        !saved.VersionFila.AsSpan().SequenceEqual(version))
                        return Conflict("Vuelve a abrir y guardar el período antes de exportar.");
                }

                var batch = await telecredit.ReadBatchAsync(Actor, input.PlanId, version, input.Kind, ct);
                if (!IsBenefit(input.Kind))
                {
                    var selected = input.SelectedWorkerIds.ToHashSet();
                    var payments = (batch.Abonos ?? []).Where(payment => selected.Contains(payment.TrabajadorId)).ToArray();
                    if (payments.Length != selected.Count)
                        return Conflict("La selección contiene trabajadores que no pertenecen al lote. Vuelve a abrir el período.");

                    batch = batch with { Abonos = payments };
                }

                var result = Telecredit.Generate(batch, input.Kind, processDate, today, input.Reference, input.ValidateIdentity);
                if (result.File is { } file)
                    return File(file.Bytes, "text/plain", file.Name);
                errors = result.Errors;
            }
            catch (SqlException error) when (error.Number == 50000)
            {
                errors = ["Vuelve a abrir el período y revisa que la planificación siga guardada y pendiente."];
            }
        }

        if (Request.Headers["X-Hyt-Save"] == "1") return UnprocessableEntity(string.Join(" ", errors));
        var plan = await repository.PlanAsync(Actor, input.Frequency, input.From, ct);
        Response.StatusCode = StatusCodes.Status422UnprocessableEntity;
        return View(PlanningView(plan.Frecuencia), new PayPlanningPage(plan, CanEdit && plan.FechaPago is null, errors, input));
    }

    private static bool ValidFrequency(string frequency) => frequency is "SEMANAL" or "QUINCENAL" or "MENSUAL" || IsBenefit(frequency);

    private static bool IsBenefit(string frequency) => frequency is "CTS" or "GRATIF";

    private static string PlanningView(string frequency) => IsBenefit(frequency) ? "Benefit" : "Index";

    [HttpGet("Reporte")]
    public async Task<IActionResult> Report(string frequency, DateOnly from, CancellationToken ct)
    {
        if (!ModelState.IsValid || !ValidFrequency(frequency) || from > new DateOnly(9999, 12, 24)
            || Start(frequency, from) != from) return BadRequest();
        var plan = await repository.ReportPlanAsync(Actor, frequency, from, ct);
        return plan.PlanId.HasValue ? View(IsBenefit(frequency) ? "BenefitReport" : "Report", plan) : NotFound();
    }

    private static bool ValidAdjustment(PayPlanAdjustment adjustment)
        => adjustment.Fecha.HasValue && adjustment.Presupuesto?.Length is null or <= 40
            && adjustment.Concepto?.Length is null or <= 300 && ValidAmount(adjustment.Importe)
            && (adjustment.BasePorcentaje is null || adjustment.ConceptoId > 0 && ValidAmount(adjustment.BasePorcentaje.Value))
            && (adjustment.Porcentaje is null ||
                adjustment.ConceptoId > 0 && adjustment.Porcentaje is >= 0 and <= 100 &&
                decimal.Round(adjustment.Porcentaje.Value, 4) == adjustment.Porcentaje)
            && (adjustment.Tipo == "EXTRA" && adjustment.ConceptoId is null && adjustment.Horas is >= 1 and <= 24
                && (!string.IsNullOrWhiteSpace(adjustment.Presupuesto) || !string.IsNullOrWhiteSpace(adjustment.Concepto))
                || adjustment.Tipo == "ABONO" && adjustment.ConceptoId > 0 && adjustment.Horas == 0
                || adjustment.Tipo == "DESCUENTO" && adjustment.Horas == 0
                && (adjustment.ConceptoId > 0 || adjustment.Importe > 0 && !string.IsNullOrWhiteSpace(adjustment.Concepto)));

    internal static DateOnly FirstPaymentDate(string frequency, DateOnly from) => frequency switch
    {
        "CTS" => from.AddMonths(6),
        "GRATIF" when from.Month == 7 => from.AddMonths(5),
        "GRATIF" => from.AddMonths(6),
        _ => from
    };

    private static DateOnly Start(string frequency, DateOnly date) => frequency switch
    {
        "GRATIF" => new DateOnly(date.Year, date.Month <= 6 ? 1 : 7, 1),
        "CTS" when date.Month >= 11 => new DateOnly(Math.Min(date.Year, 9998), 11, 1),
        "CTS" when date.Month >= 5 => new DateOnly(date.Year, 5, 1),
        "CTS" when date.Year > 1 => new DateOnly(date.Year - 1, 11, 1),
        "CTS" => new DateOnly(1, 5, 1),
        "SEMANAL" => date.AddDays(-(((int)date.DayOfWeek + 6) % 7)),
        "QUINCENAL" => new(date.Year, date.Month, date.Day <= 15 ? 1 : 16),
        _ => new(date.Year, date.Month, 1)
    };

    private static bool ValidLine(PayPlanLineInput line)
        => line.TrabajadorId > 0 && line.MinutosExtra >= 0 && ValidAmount(line.Base) && ValidAmount(line.ImporteExtra)
            && ValidAmount(line.Descuento) && line.Descuento <= line.Base + line.ImporteExtra;

    private static bool ValidAmount(decimal amount)
        => amount is >= 0 and <= 9999999999999999.99m && decimal.Round(amount, 2) == amount;
}

public sealed record PayPlanReceiptPage(PayPlanReceipt Receipt, long PlanId, DateOnly IssuedOn, IReadOnlyList<string> Missing);

public sealed record PayPlanningPage(PayPlan Plan, bool CanEdit,
    IReadOnlyList<string>? TelecreditErrors = null, TelecreditExportForm? TelecreditInput = null);

public sealed class TelecreditExportForm
{
    public long PlanId { get; set; }
    public string Frequency { get; set; } = "";
    public DateOnly From { get; set; }
    public string? Version { get; set; }
    public string Kind { get; set; } = "";
    [Required] public DateOnly? ProcessDate { get; set; }
    [Required, StringLength(40)] public string? Reference { get; set; }
    public bool ValidateIdentity { get; set; }
    public long[] SelectedWorkerIds { get; set; } = [];
}
public sealed record PayPlanAdjustmentField(string Prefix, PayPlanAdjustment? Value, DateOnly From, DateOnly To,
    IReadOnlyList<PayPlanConcept> Concepts);

public sealed class PayPlanForm
{
    public string Frequency { get; set; } = "";
    public DateOnly? From { get; set; }
    public string? Version { get; set; }
    public List<PayPlanLineInput> Lines { get; set; } = [];
}
