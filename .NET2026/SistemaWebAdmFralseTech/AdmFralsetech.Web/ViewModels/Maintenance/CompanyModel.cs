using AdmFralsetech.Application.Maintenance;
namespace AdmFralsetech.Web.ViewModels.Maintenance;
// Firma: FRANCO LARA - 17/11/2026 | Catálogo de firmas con nombre, estado y predeterminada.
// Firma: FRANCO LARA - 05/12/2026 | Correlativo de cotizaciones y series de comprobantes de FralseTech.
public sealed record QuotationNumberModel(QuotationNumbering Current, bool CanEdit, string Prefix, bool IncludeYear, bool YearlyReset, int Digits, string Next, string? Reason)
{
    public long SuggestedNext => Current.Ultimo + 1;
}

public sealed record SeriesModel(IReadOnlyList<DocumentSeries> Series, bool CanEdit);

public sealed record CompanyModel(MaintenanceEditInput Input, RecordSnapshot? Record, bool CanEdit, int Page)
{
    public IReadOnlyList<BudgetSignatureOption> Signatures { get; init; } = [];
    public IReadOnlyDictionary<string, IReadOnlyList<CatalogOption>> Catalogs { get; init; } = new Dictionary<string, IReadOnlyList<CatalogOption>>();
}
