using GestionServicios.Application.Followup;

namespace GestionServicios.Application.Payroll;

public sealed record PaymentEvidence(string? Observation, DocumentAttachment[] Attachments);

public sealed record PayPlan(long? PlanId, byte[]? VersionFila, string Frecuencia, DateOnly Desde,
    DateOnly Hasta, PayPlanRow[] Filas, bool VerCuenta = false, DateOnly? FechaPago = null, string? ReferenciaPago = null, PayPlanConcept[]? Conceptos = null,
    bool PorIncorporar = false, string? ObservacionPago = null, DocumentAttachment[]? AdjuntosPago = null, long? NumeroPlan = null);

public sealed record PayPlanRow(long TrabajadorId, string Nombre, string Tipo, decimal Base,
    int MinutosExtra, decimal ImporteExtra, decimal Descuento, PayPlanAdjustment[]? Ajustes = null,
    string? Banco = null, string? Cuenta = null, string? Cci = null, decimal? SueldoMensual = null, string? Cargo = null, bool Incluido = true, DateOnly? FechaIngreso = null, string? CuentaCts = null, decimal? BasePrevisional = null, bool PuedeImprimirConstancia = false)
{
    public decimal Neto => Base + ImporteExtra - Descuento;
}

public sealed class PayPlanLineInput
{
    public long TrabajadorId { get; set; }
    public decimal Base { get; set; }
    public int MinutosExtra { get; set; }
    public decimal ImporteExtra { get; set; }
    public decimal Descuento { get; set; }
    public PayPlanAdjustment[]? Ajustes { get; set; }
    public bool AjustesDetallados { get; set; }
    public bool Incluido { get; set; } = true;
}

public sealed record PayPlanAdjustment(string Tipo, DateOnly? Fecha, string? Presupuesto, string? Concepto,
    int Horas, decimal Importe, long? ConceptoId = null, decimal? Porcentaje = null, decimal? BasePorcentaje = null);

public sealed record StoredPayPlanReport(long PlanId, long NumeroPlan, string Frecuencia, DateOnly Desde, DateOnly Hasta,
    DateOnly? FechaPago, string? ReferenciaPago, string? ObservacionPago,
    long Trabajadores, decimal Importe, DocumentAttachment[]? AdjuntosPago);

public sealed record PayPlanReceipt(bool Pagado, string? Trabajador, string? Documento, DateOnly? Desde,
    DateOnly? Hasta, DateOnly? FechaPago, decimal Importe, string? Moneda, string? Operacion, long? NumeroPlan,
    string? Banco, string? CuentaUltimos4, string? RazonSocial, string? Ruc);

public interface IPayPlanningRepository
{
    Task<PayPlan> PlanAsync(string actor, string frequency, DateOnly from, CancellationToken ct);
    Task<StoredPayPlanReport[]> ReportPlansAsync(string actor, string series, DateOnly from, DateOnly to,
        string? frequency, string? worker, CancellationToken ct);
    Task<PayPlan> ReportPlanAsync(string actor, string frequency, DateOnly from, CancellationToken ct);
    Task<PayPlanReceipt?> ReceiptAsync(string actor, long planId, long workerId, CancellationToken ct);
    Task<long> ConfirmPlanAsync(string actor, string frequency, DateOnly from, byte[] version,
        DateOnly date, string reference, CancellationToken ct, PaymentEvidence? evidence = null);
    Task<long> SavePlanAsync(string actor, string frequency, DateOnly from, byte[]? version,
        IReadOnlyList<PayPlanLineInput> lines, CancellationToken ct);
}
