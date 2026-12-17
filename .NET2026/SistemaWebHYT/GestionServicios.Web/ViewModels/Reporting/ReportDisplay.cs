// Firma: FRANCO LARA | Create date: 12/12/2026 | Muestra el FICO de la tienda seleccionada solo en el resumen de los reportes integrales.
using System.Globalization;
using System.Text.Json;
using GestionServicios.Application.Reporting;
using GestionServicios.Application.Budgets;
using GestionServicios.Web.ViewModels.Budgets;
using GestionServicios.Web.ViewModels.Shared;
namespace GestionServicios.Web.ViewModels.Reporting;
public static class ReportDisplay
{
    private static readonly IReadOnlyDictionary<string,string> OrderStates = new Dictionary<string,string>
    {
        ["REGISTRADA"]="Registrado", ["EJECUTADO"]="Ejecutado", ["CONFIRMADO"]="Confirmado", ["FACTURADO"]="Facturado"
    };

    public static IReadOnlyDictionary<string,string> States(string kind)=>ReportKinds.IsBudget(kind)?BudgetStates.Labels:OrderStates;
    // Firma: FRANCO LARA | Create date: 10/12/2026 | Integra la subida pendiente al selector de estado y conserva el filtro en consultas e impresiones.
    public static IEnumerable<KeyValuePair<string,string>> StateOptions(string kind, bool includePendingUpload)
    {
        foreach (var state in States(kind))
        {
            yield return state;
            if (includePendingUpload && state.Key == "EJECUTADO")
                yield return new(PendingUploadState, PendingUploadFilter);
        }

        if (includePendingUpload && ReportKinds.IsBudget(kind))
            yield return new(PendingUploadState, PendingUploadFilter);
    }

    public static string? StateFilterValue(string? state, bool pendingUpload) =>
        pendingUpload && state is (null or "EJECUTADO") ? PendingUploadState : state;

    public static string CurrencySymbol(string code) => code switch
    {
        "PEN" => "S/",
        "USD" => "$",
        _ => code
    };

    public static string Money(string currency, decimal? amount, string unavailable = "Pendiente")
    {
        if (!amount.HasValue) return unavailable;
        var number = ReportingDates.Number(amount);
        var symbol = CurrencySymbol(currency);
        return string.IsNullOrWhiteSpace(symbol) ? number : $"{symbol} {number}";
    }

    public static string State(string code, bool budget = false)
    {
        if (code == PendingUploadState) return PendingUploadFilter;
        return budget ? BudgetStates.Label(code) : OrderStates.GetValueOrDefault(code, code == "CANCELADA" ? "Cancelada" : code);
    }
    public static string Date(JsonElement row,string key)=>DateTimeOffset.TryParse(BudgetRecord.Text(row,key),CultureInfo.InvariantCulture,DateTimeStyles.AssumeUniversal,out var date)?TimeZoneInfo.ConvertTime(date,ReportingDates.Lima).ToString("dd/MM/yyyy HH:mm"):"—";
    public static string BusinessDate(JsonElement row,string key)=>DateOnly.TryParse(BudgetRecord.Text(row,key).Split('T')[0],out var date)?date.ToString("dd/MM/yyyy"):"—";
    public const string PendingUploadState = "PENDIENTE_SUBIDA";
    public const string PendingUploadFilter = "Pendiente de subida a plataforma";

    public static string PlatformUpload(JsonElement row) =>
        row.TryGetProperty("PendienteSubida", out var pending) && pending.ValueKind == JsonValueKind.True
            ? "Pendiente de subida"
            : BusinessDate(row, "FechaSubidaPlataforma");

    public static Dictionary<string,string> Query(ReportModel model,int? page=null)
    {
        var f=model.Filters??new ReportFilter();
        var state=StateFilterValue(f.State,f.PendingUpload);
        return new(){["clientId"]=model.CustomerStore?.Client?.Id.ToString(CultureInfo.InvariantCulture)??"",["storeId"]=model.CustomerStore?.Store?.Id.ToString(CultureInfo.InvariantCulture)??"",["kind"]=model.Kind,["from"]=model.From.ToString("yyyy-MM-dd"),["to"]=model.To.ToString("yyyy-MM-dd"),["search"]=f.Search??"",["state"]=state??"",["type"]=f.Type??"",["pendingGuide"]=f.PendingGuide.ToString().ToLowerInvariant(),["pendingOrder"]=f.PendingOrder.ToString().ToLowerInvariant(),["pendingConfirmation"]=f.PendingConfirmation.ToString().ToLowerInvariant(),["pendingInvoice"]=f.PendingInvoice.ToString().ToLowerInvariant(),["pendingUpload"]=(f.PendingUpload&&state!=PendingUploadState).ToString().ToLowerInvariant(),["page"]=(page??1).ToString(CultureInfo.InvariantCulture)};
    }
    public static string QueryString(ReportModel model,int? page=null)=>string.Join("&",Query(model,page).Select(pair=>Uri.EscapeDataString(pair.Key)+"="+Uri.EscapeDataString(pair.Value)));
    public static bool ShowsStoreFico(string kind) => kind is "PRESUPUESTO" or "OC_CLIENTE";

    public static string Filters(ReportModel model)
    {
        var f=model.Filters??new ReportFilter();
        var state=StateFilterValue(f.State,f.PendingUpload);
        var parts=new List<string>{(model.Kind switch { _ when ReportKinds.UsesIssueDate(model.Kind) => "Emisión: ", ReportKinds.PendingOrders => "Ejecución: ", _ => "Registro: " })+model.From.ToString("dd/MM/yyyy")+" al "+model.To.ToString("dd/MM/yyyy"),"Estado: "+(state is null?"Todos":State(state,ReportKinds.IsBudget(model.Kind))),"Tipo: "+(f.Type=="INVITACION"?"Invitación":f.Type=="EMERGENCIA"?"Emergencia":"Todos"),"Buscar: "+(string.IsNullOrWhiteSpace(f.Search)?"Todos":f.Search)};
        if (model.CustomerStore?.Client is { } client) parts.Add("Cliente: " + client.Name);
        if (model.CustomerStore?.Store is { } store)
            parts.Add("Tienda: " + (ShowsStoreFico(model.Kind) ? StoreDisplay.Label(store.Name, store.Fico) : store.Name));
        if(f.PendingGuide)parts.Add("Pendiente de guía");if(f.PendingOrder)parts.Add("Pendiente de OC del cliente");if(f.PendingConfirmation)parts.Add("Pendiente de confirmación del cliente");if(f.PendingInvoice)parts.Add("Pendiente de facturar");if(f.PendingUpload&&state!=PendingUploadState)parts.Add(PendingUploadFilter);return string.Join(" · ",parts);
    }
}
