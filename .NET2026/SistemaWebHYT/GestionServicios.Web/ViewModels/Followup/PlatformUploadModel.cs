using GestionServicios.Application.Followup;

namespace GestionServicios.Web.ViewModels.Followup;

public sealed record PlatformUploadItem(string? Id, string? Version);

public sealed record PlatformUploadModel(DocumentPage Page, Dictionary<string,string> Query, string ReturnUrl, DateOnly Today)
{
    public const int SelectionLimit = 500;
    public Dictionary<string,string> ForPage(int page) => new(Query) { ["page"] = page.ToString() };
}
