using GestionServicios.Application.Followup;

namespace GestionServicios.Application.Payroll;

public sealed record PayrollObligation(long ObligacionId, string Tipo, string Entidad, DateOnly Mes,
    decimal Importe, DateOnly Vencimiento, DateOnly? FechaPago, string? ReferenciaPago, byte[] VersionFila, string Estado,
    string? ObservacionPago = null, DocumentAttachment[]? AdjuntosPago = null, PensionEstimateWorker[]? Aportes = null)
{
    public bool AportesCuadrados() => Aportes is { Length: > 0 } && Aportes.Sum(row => row.Estimado) == Importe;
}
public sealed record SctrPolicy(long PolizaId, string Aseguradora, string NumeroPoliza, string Cobertura,
    DateOnly VigenciaDesde, DateOnly VigenciaHasta, byte[] VersionFila, string Estado, SctrWorker[]? Trabajadores = null,
    long? ArchivoId = null, string? NombreAdjunto = null);
public sealed record SctrWorker(long TrabajadorId, string Nombre);
public sealed record PayrollObligations(DateOnly Mes, PayrollObligation[] Obligaciones, SctrPolicy[] Polizas, SctrWorker[]? PersonalActivo = null, long? PlanId = null);

public sealed record PensionPlanLine(long Id, string? VersionHex, string Tipo, string Entidad, decimal Importe, DateOnly Vencimiento, IReadOnlyList<PensionWorkerContribution>? Aportes = null);
public sealed record PensionWorkerContribution(string Documento, decimal Aporte);

public sealed record PensionEstimate(string Entidad, string Regimen, decimal Porcentaje, decimal BaseMensual, decimal Estimado,
    PensionEstimateWorker[]? Trabajadores = null);
public sealed record PensionEstimateWorker(string Documento, string Nombre, decimal SueldoMensual, decimal Estimado);

public sealed record PayrollCatalogEntry(string Nombre, string? Regimen);
public sealed record PayrollCatalog(PayrollCatalogEntry[] Bancos, PayrollCatalogEntry[] Entidades);

public interface IPayrollCatalogRepository
{
    Task<PayrollCatalog> CatalogAsync(string actor, CancellationToken ct);
}

public interface IPayrollObligationsRepository
{
    Task<PayrollObligations> ObligationsAsync(string actor, DateOnly month, CancellationToken ct);
    Task<IReadOnlyList<PensionEstimate>> PensionEstimatesAsync(string actor, DateOnly month, CancellationToken ct, bool includeWorkers = false);
    Task<long> SavePensionPlanAsync(string actor, DateOnly month, IReadOnlyList<PensionPlanLine> lines, CancellationToken ct);
    Task<long> SavePensionRateAsync(string actor, string entity, decimal rate, CancellationToken ct);
    Task<long> SaveObligationAsync(string actor, PayrollObligation input, CancellationToken ct, bool preservePayment = false);
    Task<DocumentAttachment?> PolicyAttachmentAsync(string actor, long policyId, CancellationToken ct);
    Task AttachPolicyAsync(string actor, long policyId, long? previousFileId, DocumentAttachment file, CancellationToken ct);
    Task<long> SavePolicyAsync(string actor, SctrPolicy input, CancellationToken ct);
}
