namespace AdmFralsetech.Web.Navigation;

public sealed record AdmMenuItem(string Code, string Label, string Group, string Permission);
// Firma: FRANCO LARA - 05/12/2026 | Menú de FralseTech: maestros (clientes, contactos, productos y tipo de cambio), comercial, facturación y administración.
public static class AdmMenu
{
    public static readonly IReadOnlyList<AdmMenuItem> Items =
    [
        new("clientes", "Clientes", "Maestros", "CLIENTES.CONSULTAR"),
        new("contactos", "Contactos", "Maestros", "CONTACTOS.CONSULTAR"),
        new("productos", "Productos y servicios", "Maestros", "PRODUCTOS.CONSULTAR"),
        new("tipos-cambio", "Tipo de cambio", "Maestros", "TIPO_CAMBIO.CONSULTAR"),
        new("cotizaciones", "Cotizaciones", "Comercial", "COTIZACIONES.CONSULTAR"),
        new("comprobantes", "Comprobantes", "Facturación", "COMPROBANTES.CONSULTAR"),
        new("sunat", "Envíos a SUNAT", "Facturación", "COMPROBANTES.CONSULTAR"),
        new("usuarios", "Usuarios y permisos", "Administración", "USUARIOS.CONSULTAR"),
        new("configuracion", "Configuración", "Administración", "CONFIGURACION.CONSULTAR"),
        new("auditoria", "Auditoría", "Administración", "AUDITORIA.CONSULTAR")
    ];
}
