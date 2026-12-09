// Firma: FRANCO LARA - 08/12/2026 | Panel de inicio: tipo de cambio, embudo de cotizaciones, facturación, pendientes SUNAT, próximas acciones y alertas.
namespace AdmFralsetech.Application.Commercial;

public sealed class DashboardData
{
    public DateOnly Hoy { get; set; }
    public string? Nombre { get; set; }
    public DashboardRate? TipoCambio { get; set; }
    public DashboardQuotes? Cotizaciones { get; set; }
    public List<DashboardAction>? Acciones { get; set; }
    public DashboardBilling? Facturacion { get; set; }
    public List<DashboardMonth>? Meses { get; set; }
    public DashboardSunat? Sunat { get; set; }
    public List<DashboardInvoice>? Recientes { get; set; }
    public DashboardCompany? Empresa { get; set; }
}

public sealed record DashboardRate(DateOnly Fecha, decimal Compra, decimal Venta);
public sealed record DashboardQuotes(int Borradores, int Enviadas, decimal EnviadasPen, decimal EnviadasUsd, int PorVencer, int Aceptadas,
    decimal AceptadasPen, decimal AceptadasUsd, int FacturadasMes);
public sealed record DashboardAction(long Id, string Numero, short Version, string? Asunto, string Moneda, decimal Total, string Cliente, string Estado, DateOnly Vence);
public sealed record DashboardBilling(decimal? MesPen, decimal? MesUsd, int? MesDocumentos);
public sealed record DashboardMonth(DateOnly Mes, decimal TotalPen);
public sealed record DashboardSunat(int FacturasPorEnviar, int BoletasSinResumen, DateOnly? BoletaMasAntigua, int ConError, int Rechazados,
    int BajasPendientes, int Borradores, int TicketsPorConsultar)
{
    public int Total => FacturasPorEnviar + BoletasSinResumen + ConError + Rechazados + BajasPendientes + TicketsPorConsultar;
}
public sealed record DashboardInvoice(long Id, string Tipo, string Serie, long Numero, DateOnly Fecha, string Cliente, string Moneda, decimal Total, string Estado, string? EstadoSunat);
public sealed record DashboardCompany(string Ruc, string Ambiente, bool TieneCuentaDetraccion, bool TieneCuentasBancarias, bool TieneDireccion);

public interface IDashboardRepository
{
    Task<DashboardData> GetAsync(string actor, CancellationToken ct);
}
