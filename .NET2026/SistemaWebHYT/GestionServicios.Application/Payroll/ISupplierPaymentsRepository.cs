namespace GestionServicios.Application.Payroll;

public sealed record Supplier(
    long Id,
    string TaxId,
    string Name,
    string? Bank,
    string? MaskedAccount,
    string? Account,
    bool Active,
    byte[] Version,
    long Total,
    string? Cci = null,
    string? WithholdingAccount = null,
    string? Reference = null,
    string? PaymentDocument = null)
{
    public string DisplayName => SupplierNames.Display(Name, Reference);
}

// Nombre del proveedor para mostrar en pantallas: "Razón social (Referencia)". La razón social se guarda sin la referencia.
public static class SupplierNames
{
    public const int ReferenceMaxLength = 150;

    public static readonly IReadOnlyList<(string Code, string Text)> PaymentDocuments =
        [("FACTURA", "Factura"), ("RECIBO_HONORARIOS", "Recibo por Honorarios"), ("LIBRE", "Libre")];

    public static string Display(string name, string? reference)
        => string.IsNullOrWhiteSpace(reference) ? name : $"{name} ({reference.Trim()})";

    public static string? PaymentDocumentText(string? code)
        => PaymentDocuments.FirstOrDefault(item => item.Code == code).Text;
}

public sealed record SupplierCost(
    long Id,
    long BudgetId,
    string BudgetNumber,
    long SupplierId,
    string SupplierName,
    string Description,
    string Currency,
    string? Document,
    decimal Amount,
    decimal Paid,
    decimal Balance,
    string Status,
    string? Bank,
    string? Account,
    long Total,
    DateTime? CostDate = null,
    string? PurchaseInvoice = null,
    string? SupplierReference = null)
{
    public string SupplierDisplayName => SupplierNames.Display(SupplierName, SupplierReference);
}

public sealed record SupplierCostFilters(DateOnly? From, DateOnly? To, string Status, string? Search, bool IncludeBankDetails = false);

public sealed record SupplierPayment(
    long Id,
    decimal Amount,
    DateTime Date,
    string Reference,
    string Currency,
    long Total,
    string? Frequency = null,
    DateTime? PeriodFrom = null,
    DateTime? PeriodTo = null,
    DateTime? CancelledAt = null,
    string? CancellationReason = null);

public sealed record SupplierInput(
    long? Id,
    string TaxId,
    string Name,
    bool Active,
    byte[]? Version,
    bool UpdateAccount,
    string? Bank,
    string? Account,
    string? Cci = null,
    bool UpdateCci = false,
    string? WithholdingAccount = null,
    bool UpdateWithholdingAccount = false,
    string? Reference = null,
    string? PaymentDocument = null);

public sealed record SupplierCostInput(
    Guid OperationId,
    long BudgetId,
    long SupplierId,
    string Description,
    decimal Amount,
    string Currency,
    string? Document);

public sealed record SupplierPaymentInput(
    Guid OperationId,
    long CostId,
    decimal Amount,
    DateOnly Date,
    string Reference,
    string? Frequency = null,
    DateOnly? PeriodFrom = null,
    DateOnly? PeriodTo = null);

public interface ISupplierPaymentsRepository
{
    Task<IReadOnlyList<Supplier>> SuppliersAsync(string actor, long? supplierId, string? search, bool activeOnly, int page, CancellationToken ct);
    Task<IReadOnlyList<SupplierCost>> CostsAsync(string actor, long? budgetId, long? supplierId, long? costId, bool pendingOnly, int page, CancellationToken ct, SupplierCostFilters? filters = null);
    Task<IReadOnlyList<SupplierPayment>> PaymentsAsync(string actor, long costId, int page, CancellationToken ct, long? paymentId = null);
    Task<long> SaveSupplierAsync(string actor, SupplierInput input, CancellationToken ct);
    Task<long> SaveCostAsync(string actor, SupplierCostInput input, CancellationToken ct);
    Task<long> SavePaymentAsync(string actor, SupplierPaymentInput input, CancellationToken ct);
    Task<long> CancelPaymentAsync(string actor, long costId, long paymentId, string reason, CancellationToken ct);
}
