// Firma: FRANCO LARA - 02/12/2026 | Centraliza los seis estados comerciales y las dos transiciones manuales.
// Firma: FRANCO LARA - 06/11/2026 | Nombres visibles y opciones de estado; compatibilidad con códigos históricos.
// Firma: FRANCO LARA | Create date: 10/12/2026 | Oculta la transicion a No Ganada cuando existe una guia.
using System.Globalization;
using GestionServicios.Application.Budgets;
namespace GestionServicios.Web.ViewModels.Budgets;

public static class BudgetStates
{
    public static IReadOnlyDictionary<string, string> Labels { get; } = new Dictionary<string, string>
    {
        ["BORRADOR"] = "Registrado",
        ["ENVIADO"] = "Enviada",
        ["APROBADO"] = "Aceptada",
        ["LISTA_FACTURAR"] = "Lista para Facturar",
        ["FACTURADA"] = "Facturada",
        ["CANCELADO"] = "No Ganada"
    };

    public static string Label(string state) => Labels.GetValueOrDefault(state, state switch
    {
        "OBSERVADO" => "Observado (histórico)",
        "RECHAZADO" => "Rechazada (histórico)",
        "VENCIDO" => "Vencido (histórico)",
        _ => state
    });

    public static bool CanRegisterExecution(string state) => state is "APROBADO" or "LISTA_FACTURAR";

    public static string FormatSendDate(DateOnly date, TimeOnly? time) => date.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
        + (time is { } hour ? " " + hour.ToString("HH:mm", CultureInfo.InvariantCulture) : "");

    public static string? Next(string state, bool hasGuide) => state switch
    {
        "BORRADOR" => "ENVIADO",
        "ENVIADO" when !hasGuide => "CANCELADO",
        _ => null
    };

    public static string Current(BudgetRecord record) => record.Text("EstadoComercial") is { Length: > 0 } state
        ? state : BudgetRecord.Text(record.Revision, "Estado");
}
public sealed record BudgetStateModel(BudgetStateInput Input, string Number, string CurrentState);
