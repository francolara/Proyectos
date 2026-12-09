// Firma: FRANCO LARA - 05/12/2026 | Contratos del motor de mantenimientos (clientes, contactos y tipo de cambio).
using System.Text.Json;
namespace AdmFralsetech.Application.Maintenance;

public sealed record FieldDefinition(string Name, string Label, string Kind, bool Required, int MaxLength,
    string? Lookup = null, string? Default = null, string? Catalog = null, string? Hint = null);
public sealed record EntityDefinition(string Key, string Title, string DatabaseName, string Permission,
    IReadOnlyList<FieldDefinition> Fields, string? ParentField);
public sealed record MaintenanceRow(long Id, string Code, string Description, string Status, string? Extra,
    DateTimeOffset CreatedAt, string CreatedBy, DateTimeOffset? UpdatedAt, string? UpdatedBy,
    string? Detail = null, string? ClientCode = null, string? ClientName = null);
public sealed record MaintenancePage(IReadOnlyList<MaintenanceRow> Rows, long Total, int Page);
public sealed record AuditEntry(string Action, string User, DateTimeOffset RecordedAt, string? PreviousState, string? NewState, string? Changes);
public sealed record RecordSnapshot(long Id, IReadOnlyDictionary<string, JsonElement> Values, IReadOnlyList<AuditEntry> Audit, long AuditCount)
{
    public string Text(string key) => Values.TryGetValue(key, out var value) && value.ValueKind is not (JsonValueKind.Null or JsonValueKind.Undefined) ? value.ToString() : "";
}
public sealed record CatalogOption(string Code, string Label, decimal? Percentage = null);
public sealed record ValidationIssue(string Field, string Message);
public sealed class MaintenanceException(string message) : Exception(message);

public interface IMaintenanceRepository
{
    Task<MaintenancePage> ListAsync(EntityDefinition entity, string actorId, string? search, int page,
        long? parentId = null, bool activeOnly = false, CancellationToken cancellationToken = default);
    Task<RecordSnapshot?> GetAsync(EntityDefinition entity, string actorId, long id, int auditPage = 1, CancellationToken cancellationToken = default);
    Task<long> SaveAsync(EntityDefinition entity, string actorId, long? id, byte[]? version, string payload, CancellationToken cancellationToken = default);
    Task<IReadOnlyDictionary<string, IReadOnlyList<CatalogOption>>> CatalogsAsync(string actorId, CancellationToken cancellationToken = default);
}
