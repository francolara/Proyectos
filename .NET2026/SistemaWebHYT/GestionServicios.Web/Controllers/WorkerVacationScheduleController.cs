using System.ComponentModel.DataAnnotations;
using System.Security.Claims;
using GestionServicios.Application.Payroll;
using GestionServicios.Web.Security;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Data.SqlClient;

namespace GestionServicios.Web.Controllers;

// Firma: FRANCO LARA - 04/12/2026 | Programación de vacaciones del trabajador: periodos con inicio, fin y observación, consulta en pop-up desde el listado.
// Estados programada, tomada y anulada: anular exige motivo y marcar como tomada registra la salida aprobada en Vacaciones.
[Authorize(Policy = "perm:TRABAJADORES.CONSULTAR")]
[Authorize(Policy = "perm:VACACIONES.CONSULTAR")]
[Route("Planillas/Trabajadores/{id:long}/ProgramacionVacaciones")]
[ResponseCache(NoStore = true, Location = ResponseCacheLocation.None)]
public sealed class WorkerVacationScheduleController(IWorkersRepository repository, TimeProvider clock) : Controller
{
    private string Actor => User.FindFirstValue(ClaimTypes.NameIdentifier)!;

    [HttpGet("")]
    public async Task<IActionResult> Index(long id, long? scheduleId, long? cancelId, long? takeId, bool popup, CancellationToken ct)
    {
        var workers = await repository.WorkersAsync(Actor, id, null, null, 1, ct);
        if (workers.Count == 0) return NotFound();

        var worker = workers[0];
        var onPayroll = worker.Kind == "PLANILLA";
        var schedule = onPayroll ? await repository.VacationScheduleAsync(Actor, id, ct) : [];
        var canEdit = onPayroll && User.HasClaim(AccessService.PermissionClaim, "VACACIONES.EDITAR");
        VacationSchedule? Pending(long? key) => key is null ? null
            : schedule.FirstOrDefault(item => item.Id == key && item.Status == "PROGRAMADA");
        var editing = Pending(scheduleId);
        var cancelling = Pending(cancelId);
        var taking = Pending(takeId);
        if (scheduleId is not null && editing is null || cancelId is not null && cancelling is null
            || takeId is not null && taking is null) return NotFound();

        IReadOnlyList<VacationPeriod> periods = [];
        if (canEdit && taking is not null)
        {
            var today = TimeZoneInfo.ConvertTime(clock.GetUtcNow(), TimeZoneInfo.FindSystemTimeZoneById("America/Lima"));
            periods = (await repository.VacationsAsync(Actor, id, DateOnly.FromDateTime(today.DateTime), ct)).Periods;
        }

        var model = new WorkerVacationSchedulePage(id, worker.Name, onPayroll, schedule,
            canEdit ? editing : null, canEdit ? cancelling : null, canEdit ? taking : null, periods, canEdit);
        return popup || Request.Headers.XRequestedWith == "XMLHttpRequest"
            ? PartialView("_Schedule", model)
            : View(model);
    }

    [HttpPost("")]
    [Authorize(Policy = "perm:VACACIONES.EDITAR")]
    public async Task<IActionResult> Save(long id, VacationScheduleForm input, CancellationToken ct)
    {
        byte[]? version = null;
        if (input.ScheduleId.HasValue && !TryVersion(input.Version, out version)) return BadRequest();

        if (!ModelState.IsValid)
            return Finish(id, "Revisa la fecha de inicio, la fecha de fin y la observación.", new { scheduleId = input.ScheduleId });
        if (input.To < input.From)
            return Finish(id, "La fecha de fin no puede ser anterior a la fecha de inicio.", new { scheduleId = input.ScheduleId });

        try
        {
            await repository.SaveVacationScheduleAsync(Actor, id,
                new(input.From, input.To, input.Note?.Trim(), input.ScheduleId, version), ct);
            return Finish(id, input.ScheduleId is null ? "Período programado." : "Período actualizado.", success: true);
        }
        catch (SqlException error) when (error.Number == 50000)
        {
            return Finish(id, Message(error), new { scheduleId = input.ScheduleId });
        }
    }

    [HttpPost("Anular")]
    [Authorize(Policy = "perm:VACACIONES.EDITAR")]
    public async Task<IActionResult> Cancel(long id, long scheduleId, string? version, string? reason, CancellationToken ct)
    {
        if (scheduleId <= 0 || !TryVersion(version, out var rowVersion)) return BadRequest();
        reason = reason?.Trim();
        if (string.IsNullOrEmpty(reason) || reason.Length > 300)
            return Finish(id, "Indica el motivo de la anulación en hasta 300 caracteres.", new { cancelId = scheduleId });

        try
        {
            await repository.CancelVacationScheduleAsync(Actor, id, scheduleId, rowVersion!, reason, ct);
            return Finish(id, "Período anulado.", success: true);
        }
        catch (SqlException error) when (error.Number == 50000)
        {
            return Finish(id, Message(error));
        }
    }

    [HttpPost("Tomar")]
    [Authorize(Policy = "perm:VACACIONES.EDITAR")]
    public async Task<IActionResult> Take(long id, long scheduleId, string? version, long periodId, CancellationToken ct)
    {
        if (scheduleId <= 0 || !TryVersion(version, out var rowVersion)) return BadRequest();
        if (periodId <= 0)
            return Finish(id, "Selecciona el período de días reconocidos.", new { takeId = scheduleId });

        try
        {
            await repository.TakeVacationScheduleAsync(Actor, id, scheduleId, rowVersion!, periodId, ct);
            return Finish(id, "Período marcado como tomado. La salida quedó registrada en Vacaciones.", success: true);
        }
        catch (SqlException error) when (error.Number == 50000)
        {
            return Finish(id, Message(error), new { takeId = scheduleId });
        }
    }

    private static bool TryVersion(string? text, out byte[]? version)
    {
        version = null;
        try { version = Convert.FromBase64String(text ?? ""); }
        catch (FormatException) { return false; }
        return version.Length == 8;
    }

    private static string Message(SqlException error) => error.Message switch
    {
        "Las fechas se cruzan con otro periodo programado." => "Las fechas se cruzan con otro período programado.",
        "La fecha de fin no puede ser anterior a la fecha de inicio." => error.Message,
        "La programacion de vacaciones requiere un trabajador en planilla." => "La programación de vacaciones es solo para trabajadores en planilla.",
        "El registro cambio. Vuelva a abrirlo." => "El período cambió o ya no está programado. Revisa la programación y vuelve a intentarlo.",
        "Los dias exceden el saldo disponible del periodo." => "Los días del período exceden el saldo disponible de los días reconocidos elegidos.",
        "Las fechas se superponen con otras vacaciones registradas." => "Las fechas coinciden con otras salidas de vacaciones registradas.",
        "Las vacaciones requieren un trabajador en planilla y fechas desde su ingreso." => "Las vacaciones deben empezar desde la fecha de ingreso del trabajador.",
        "El periodo no corresponde al trabajador." => "El período de días reconocidos no corresponde al trabajador.",
        "Indique el motivo de la anulacion en hasta 300 caracteres." => "Indica el motivo de la anulación en hasta 300 caracteres.",
        _ => "No se pudo guardar la programación. Revisa sus datos y vuelve a intentarlo."
    };

    private RedirectToActionResult Finish(long id, string message, object? route = null, bool success = false)
    {
        TempData[success ? "SuccessMessage" : "VacationScheduleMessage"] = message;
        var values = new RouteValueDictionary(route) { ["id"] = id };
        return RedirectToAction(nameof(Index), values);
    }
}

public sealed record WorkerVacationSchedulePage(long WorkerId, string WorkerName, bool OnPayroll,
    IReadOnlyList<VacationSchedule> Schedule, VacationSchedule? Editing, VacationSchedule? Cancelling,
    VacationSchedule? Taking, IReadOnlyList<VacationPeriod> Periods, bool CanEdit)
{
    public static string StatusText(VacationSchedule item) => item.Status switch
    {
        "TOMADA" when item.VacationStatus == "ANULADA" => "Tomada (salida anulada en Vacaciones)",
        "TOMADA" => "Tomada",
        "ANULADA" => "Anulada",
        _ => "Programada"
    };
}

public sealed class VacationScheduleForm
{
    [Required] public DateOnly From { get; set; }
    [Required] public DateOnly To { get; set; }
    [StringLength(300)] public string? Note { get; set; }
    [Range(typeof(long), "1", "9223372036854775807")] public long? ScheduleId { get; set; }
    public string? Version { get; set; }
}
