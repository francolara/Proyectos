using System.Text.Json;

namespace GestionServicios.Application.Billing;

public sealed record CollectionFilter(DateOnly? From = null, DateOnly? To = null, string? Search = null,
    string? Status = null, string? Method = null, int Page = 1);

public sealed record CollectionApplication(long ComprobanteId, decimal Importe);
public sealed record CollectionOperation(Guid OperationId, DateOnly Date, string Method, string Reference,
    IReadOnlyList<CollectionApplication> Invoices);

public interface ICollectionRepository
{
    Task<JsonElement> ReadCollectionsAsync(string actor, CollectionFilter filter, CancellationToken ct,
        long? invoiceId = null, IReadOnlyList<long>? selection = null, long? operationId = null);
    Task<long> SaveCollectionAsync(string actor, CollectionOperation operation, CancellationToken ct);
}
