namespace GestionServicios.Application.Payroll;

public sealed record VacationSchedule(long Id, DateTime From, DateTime To, int Days, string? Note, byte[] Version,
    string Status = "PROGRAMADA", DateTime? CancelledAt = null, string? CancelReason = null, long? VacationId = null, string? VacationStatus = null);
public sealed record VacationScheduleInput(DateOnly From, DateOnly To, string? Note, long? Id, byte[]? Version);
