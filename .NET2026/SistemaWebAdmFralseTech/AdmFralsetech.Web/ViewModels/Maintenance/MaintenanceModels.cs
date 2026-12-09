using AdmFralsetech.Application.Maintenance;
using AdmFralsetech.Web.ViewModels.Shared;

namespace AdmFralsetech.Web.ViewModels.Maintenance;

// Firma: FRANCO LARA - 05/12/2026 | Modelos de listado y ficha para clientes, contactos y tipo de cambio.
public sealed class MaintenanceListModel
{
    public required EntityDefinition Entity { get; init; }
    public required GridModel Grid { get; init; }
    public string Search { get; init; } = "";
    public long? ParentId { get; init; }
    public string? ParentLabel { get; init; }
    public bool CanEdit { get; init; }
    public bool CanPrint { get; init; }
}
public sealed class MaintenanceEditInput
{
    public long? Id { get; set; }
    public string? RowVersion { get; set; }
    public Dictionary<string, string?> Fields { get; set; } = [];
    public string? ReturnUrl { get; set; }
}
public sealed class MaintenanceFormModel
{
    public required EntityDefinition Entity { get; init; }
    public required MaintenanceEditInput Input { get; init; }
    public RecordSnapshot? Record { get; init; }
    public IReadOnlyDictionary<string, string> ReferenceLabels { get; init; } = new Dictionary<string, string>();
    public IReadOnlyDictionary<string, IReadOnlyList<CatalogOption>> Catalogs { get; init; } = new Dictionary<string, IReadOnlyList<CatalogOption>>();
    public bool ReadOnly { get; init; }
    public bool CanEdit { get; init; }
    public int AuditPage { get; init; } = 1;
    public string? Error { get; init; }
}
