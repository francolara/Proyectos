using System.Text.Json;
using GestionServicios.Application.Budgets;
using GestionServicios.Web.ViewModels.Budgets;

namespace GestionServicios.Web.ViewModels.Followup;

public sealed record ConfirmationPacketFile(string Name, string? Url);

public sealed record ConfirmationPacketModel(
    string Number, string Position, string GuideMark, string OrderMark, string SuggestedName,
    IReadOnlyList<string> MissingFields, IReadOnlyList<ConfirmationPacketFile> OrderFiles,
    IReadOnlyList<ConfirmationPacketFile> GuideFiles)
{
    public static ConfirmationPacketModel Create(JsonElement context, JsonElement order,
        IReadOnlyList<ConfirmationPacketFile> orderFiles, IReadOnlyList<ConfirmationPacketFile> guideFiles)
    {
        var number = BudgetRecord.Text(order, "NumeroOCCliente").Trim();
        var position = BudgetRecord.Text(order, "Posicion").Trim();
        var fico = BudgetRecord.Text(context, "TiendaCentroSAPFICO").Trim();
        var marks = ConfirmationPacketLabels.Create(number, position, fico, BudgetRecord.Text(context, "TiendaNombre"),
            BudgetRecord.Text(order, "Observacion").Trim());
        var missing = new List<string>();
        if (position.Length == 0) missing.Add("posición");
        if (fico.Length == 0) missing.Add("FICO de la tienda");
        if (string.IsNullOrWhiteSpace(BudgetRecord.Text(order, "Observacion"))) missing.Add("descripción de la OC");

        return new(number, position, marks.GuideMark, marks.OrderMark, marks.SuggestedName,
            missing, orderFiles, guideFiles);
    }
}

public sealed record ConfirmationPacketLabels(string Store, string GuideMark, string OrderMark, string SuggestedName)
{
    public static ConfirmationPacketLabels Create(string number, string position, string fico, string storeName, string description)
    {
        var store = BudgetPrintModel.StoreCodeOrName(storeName);
        var positionMark = position.Length == 0 ? "" : "POS" + position;
        return new(store, Join("-", number, positionMark, fico), Join(" - ", Join(" ", fico, store), positionMark),
            BudgetPrintModel.SafeFileName(Join("_", number, position, fico, "H Y T SERVICIOS GENERALES", description)));
    }

    private static string Join(string separator, params string[] parts) =>
        string.Join(separator, parts.Where(part => part.Length > 0));
}
