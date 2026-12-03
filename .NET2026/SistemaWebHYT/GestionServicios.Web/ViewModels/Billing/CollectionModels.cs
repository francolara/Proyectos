using System.Text.Json;
using GestionServicios.Application.Billing;

namespace GestionServicios.Web.ViewModels.Billing;

public sealed record CollectionList(CollectionFilter Filter, JsonElement Data, bool CanEdit);

public sealed class CollectionInput
{
    public Guid OperationId { get; set; }
    public DateOnly? Date { get; set; }
    public string? Method { get; set; }
    public string? Reference { get; set; }
    public List<CollectionRowInput> Rows { get; set; } = [];
}

public sealed class CollectionRowInput
{
    public long InvoiceId { get; set; }
    public decimal? Amount { get; set; }
}

public sealed record CollectionForm(CollectionInput Input, IReadOnlyList<JsonElement> Invoices, DateOnly Today);

public static class CollectionPage
{
    public static readonly string[] Statuses = ["PENDIENTE", "CANCELADA", "ANULADA"];
    public static readonly string[] DirectMethods = ["TRANSFERENCIA", "DEPOSITO", "CHEQUE", "EFECTIVO", "OTRO"];

    public static string Status(string? value) => value switch
    {
        "PENDIENTE" => "Pendiente",
        "CANCELADA" => "Cancelada",
        "ANULADA" => "Anulada",
        _ => "—"
    };

    public static string Method(string? value) => value switch
    {
        "TRANSFERENCIA" => "Transferencia",
        "DEPOSITO" => "Depósito",
        "CHEQUE" => "Cheque",
        "EFECTIVO" => "Efectivo",
        "OTRO" => "Otro",
        "FACTORING" => "Factoring",
        "MIXTO" => "Mixto",
        _ => "—"
    };
}
