using System.Text.Json;
namespace GestionServicios.Application.Reporting;
public sealed record ReportAmount(string Currency,decimal? Amount,long Count);
public sealed record ReportPage(IReadOnlyList<JsonElement> Rows,long Total,IReadOnlyList<ReportAmount> Amounts,int Page);
public static class ReportKinds
{
    public const string Dispatch = "CUADRO_ENVIO";
    public const string PendingOrders = "PENDIENTES_OC";
    public const string PendingHes = "PENDIENTES_HES";
    public const string OrderTracking = "SEGUIMIENTO_OC";
    public const string BudgetTracking = "SEGUIMIENTO_PRESUPUESTO";
    public static bool IsWorksheet(string kind) => kind is Dispatch or PendingOrders or PendingHes or BudgetTracking;
    public static bool ShowsPlatformUpload(string kind) => kind is "OC_CLIENTE" or OrderTracking or Dispatch;
    public static bool UsesIssueDate(string kind) => kind is Dispatch or PendingHes or BudgetTracking;
    public static bool IsBudget(string kind) => kind == "PRESUPUESTO" || IsWorksheet(kind);
    public static string Permission(string kind) => IsBudget(kind) ? "PRESUPUESTOS.CONSULTAR" : "OC_CLIENTE.CONSULTAR";

    public static IReadOnlyDictionary<string,string> All {get;}=new Dictionary<string,string>{{"PRESUPUESTO","Presupuesto"},{"OC_CLIENTE","Orden de Compra - Cliente"},{Dispatch,"Cuadro de envío"},{PendingOrders,"Cuadro de pendientes de OC"},{PendingHes,"Cuadro de pendientes HES"},{OrderTracking,"Cuadro de seguimiento de OC"},{BudgetTracking,"Cuadro de seguimiento de presupuestos"}};
}
public static class ReportSituations
{
    public static IReadOnlyDictionary<string,string> All {get;}=new Dictionary<string,string>{{"SIN_CONFIRMAR","Sin confirmar"},{"CONFIRMADAS","Confirmadas sin marcado"},{"LISTAS","Listas para marcar"},{"FACTURADAS","Marcadas Facturado"}};
}
public sealed record ReportFilter(string? Search=null,string? State=null,string? Type=null,bool PendingGuide=false,bool PendingOrder=false,bool PendingConfirmation=false,bool PendingInvoice=false,bool Export=false,bool PendingUpload=false);
public interface IReportingRepository
{
    Task<JsonElement> DashboardAsync(string actor,DateTimeOffset from,DateTimeOffset until,CancellationToken ct,string? client=null,string? store=null,int queuePage=1);
    Task<ReportPage> ReportAsync(string actor,string kind,DateTimeOffset from,DateTimeOffset until,int page,CancellationToken ct,string? client=null,string? store=null,string? situation=null,ReportFilter? filters=null,long? clientId=null,long? storeId=null);
}