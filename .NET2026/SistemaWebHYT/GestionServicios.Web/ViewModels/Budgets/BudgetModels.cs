using System.Text.Json;
using GestionServicios.Application.Budgets;
using GestionServicios.Web.ViewModels.Shared;
namespace GestionServicios.Web.ViewModels.Budgets;

public sealed class BudgetInputModel
{
    public long? Id { get; set; }
    public long? RevisionId { get; set; }
    public string? HeaderVersion { get; set; }
    public string? RevisionVersion { get; set; }
    public bool NewRevision { get; set; }
    public string? ReturnUrl { get; set; }
    public BudgetDraft Draft { get; set; }=new();
    public BudgetVersion? Original()
    {
        if(!Id.HasValue&&!RevisionId.HasValue)return null;
        var header=Convert.FromBase64String(HeaderVersion??"");var revision=Convert.FromBase64String(RevisionVersion??"");
        if(Id is not >0||RevisionId is not >0||header.Length!=8||revision.Length!=8)throw new FormatException("Falta la versión del registro.");
        return new(Id.Value,RevisionId.Value,"",0,header,revision);
    }
}
public sealed record BudgetListModel(GridModel Grid,FilterModel Filter,bool CanEdit,IReadOnlyList<StateKpi>? Kpis=null);
public sealed record BudgetFormModel(BudgetInputModel Input,BudgetRecord? Record,JsonElement Defaults,bool ReadOnly,bool CanEdit,string ClientLabel,string StoreLabel,int AuditPage=1);
public sealed record BudgetLineModel(BudgetDraftLine Line,string Index,string? UnitPrice=null,string? Total=null,IReadOnlyList<(string Code,string Description)>? Units=null,bool IsPreviousFormat=false,bool CanReorder=false);
public sealed class BudgetStateInput
{
    public long Id { get; set; }
    public long RevisionId { get; set; }
    public string? HeaderVersion { get; set; }
    public string? RevisionVersion { get; set; }
    public string NewState { get; set; }="";
    public string? EventDate { get; set; }
    public string? SendTime { get; set; }
    public string? Reason { get; set; }
    public string? ReturnUrl { get; set; }
}

public sealed record BudgetCorrection(BudgetRecord Record, string Operation, string ReturnUrl)
{
    public const string ChangeType = "CAMBIAR_TIPO";
    public const string Delete = "ELIMINAR";
    public bool IsDelete => Operation == Delete;
    public bool IsEmergency => Record.Text("TipoAtencion") == "EMERGENCIA";
    public bool ReleaseNumber => Record.Data.GetProperty("LiberaNumero").ValueKind == JsonValueKind.True;
    public string? NextNumber => IsDelete ? null : Record.Text("NumeroDestino");

    public static bool Allows(BudgetRecord record, string operation)
    {
        var revision = record.Revision;
        if (BudgetStates.Current(record) != "BORRADOR" || BudgetRecord.Text(revision, "Estado") != "BORRADOR"
            || BudgetRecord.Text(revision, "FechaEnvio") != "" || record.Text("GuiaId") != "" || record.Text("OrdenCompraId") != ""
            || record.Data.GetProperty("Revisiones")[0].GetProperty("RevisionId").GetInt64() != revision.GetProperty("RevisionId").GetInt64()
            || !record.Data.TryGetProperty("LiberaNumero", out var release) || release.ValueKind is not (JsonValueKind.True or JsonValueKind.False))
            return false;
        return operation switch
        {
            ChangeType => !string.IsNullOrWhiteSpace(record.Text("NumeroDestino")),
            Delete => record.Data.TryGetProperty("PuedeEliminar", out var allowed) && allowed.ValueKind == JsonValueKind.True,
            _ => false
        };
    }
}
