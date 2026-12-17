namespace GestionServicios.Application.Maintenance;

public sealed record CustomerStoreOption(long Id, string Code, string Name, string? Fico = null);
public sealed record CustomerStoreOptions(IReadOnlyList<CustomerStoreOption> Rows, long Total, int Page);
public sealed record CustomerStoreSelection(CustomerStoreOption? Client = null, CustomerStoreOption? Store = null);

public interface ICustomerStoreFilters
{
    Task<CustomerStoreOptions> ListAsync(string actor, long? clientId, string? search, int page, CancellationToken ct);
    Task<CustomerStoreSelection?> ResolveAsync(string actor, long? clientId, long? storeId, CancellationToken ct);
}
