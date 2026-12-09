namespace AdmFralsetech.Application.Maintenance;

// Firma: FRANCO LARA - 05/12/2026 | Maestros de FralseTech: clientes, contactos por cliente, tipo de cambio y productos y servicios.
// Lista cerrada compilada; nunca se aceptan nombres de tabla/SP desde formularios.
public static class MaintenanceDefinitions
{
    public static IReadOnlyList<CatalogOption> EntityTypes { get; } = [new("JURIDICA", "Persona jurídica"), new("NATURAL", "Persona natural")];
    public static IReadOnlyList<CatalogOption> PaymentTerms { get; } = [new("CONTADO", "Contado"), new("CREDITO", "Crédito")];
    public static IReadOnlyList<CatalogOption> ProductTypes { get; } = [new("SERVICIO", "Servicio"), new("BIEN", "Producto (bien)")];
    public static IReadOnlyList<CatalogOption> Modalities { get; } = [new("FIJO", "Precio fijo"), new("HORA", "Por hora"), new("MENSUAL", "Mensual recurrente")];

    public static IReadOnlyList<EntityDefinition> All { get; } =
    [
        new("clientes", "Clientes", "Cliente", "CLIENTES", [
            new("Codigo", "Código interno", "AutoCode", false, 40),
            new("TipoEntidad", "Tipo de cliente", "Select", true, 20, Default: "JURIDICA", Catalog: "EntityType"),
            new("TipoIdentificacion", "Tipo de documento", "Select", false, 1, Default: "6", Catalog: "IdentityDocument"),
            new("NumeroIdentificacion", "Número de documento", "Text", false, 15, Hint: "RUC de 11 dígitos o DNI de 8."),
            new("RazonSocial", "Razón social", "Text", false, 200),
            new("Nombres", "Nombres", "Text", false, 150),
            new("Apellidos", "Apellidos", "Text", false, 150),
            new("NombreComercial", "Nombre comercial", "Text", false, 200),
            new("DireccionFiscal", "Dirección fiscal", "Text", false, 300),
            new("CodigoUbigeo", "Ubigeo", "Ubigeo", false, 6),
            new("CorreoComprobantes", "Correo para comprobantes", "Email", false, 256),
            new("Telefono", "Teléfono", "Text", false, 50),
            new("CondicionPago", "Condición de pago", "Select", true, 10, Default: "CONTADO", Catalog: "PaymentTerm"),
            new("DiasCredito", "Días de crédito", "Integer", false, 3),
            new("AgenteRetencion", "Agente de retención", "Boolean", true, 0, Default: "false"),
            new("Activo", "Activo", "Boolean", true, 0, Default: "true")
        ], null),
        new("contactos", "Contactos", "ContactoCliente", "CONTACTOS", [
            new("ClienteId", "Cliente", "Reference", true, 0, Lookup: "clientes"),
            new("Nombre", "Nombre completo", "Text", true, 150),
            new("Cargo", "Cargo", "Text", false, 100),
            new("Correo", "Correo electrónico", "Email", false, 256),
            new("Telefono", "Teléfono", "Text", false, 50),
            new("Principal", "Contacto principal", "Boolean", true, 0, Default: "false"),
            new("RecibeCotizaciones", "Recibe cotizaciones", "Boolean", true, 0, Default: "true"),
            new("RecibeComprobantes", "Recibe comprobantes", "Boolean", true, 0, Default: "false"),
            new("Activo", "Activo", "Boolean", true, 0, Default: "true")
        ], "ClienteId"),
        new("tipos-cambio", "Tipo de cambio", "TipoCambio", "TIPO_CAMBIO", [
            new("Fecha", "Fecha", "Date", true, 0),
            new("Compra", "Compra (S/ por US$)", "Rate", true, 0, Hint: "Hasta cuatro decimales."),
            new("Venta", "Venta (S/ por US$)", "Rate", true, 0, Hint: "Hasta cuatro decimales."),
            new("Fuente", "Fuente", "Text", false, 60, Default: "SUNAT")
        ], null),
        new("productos", "Productos y servicios", "ProductoServicio", "PRODUCTOS", [
            new("Codigo", "Código", "Text", false, 40, Hint: "Déjalo vacío para asignarlo automáticamente (PRD-00001)."),
            new("Tipo", "Tipo", "Select", true, 10, Default: "SERVICIO", Catalog: "ProductType"),
            new("Descripcion", "Descripción", "Text", true, 250),
            new("DescripcionLarga", "Descripción larga", "LongText", false, 4000, Hint: "Se muestra en gris debajo del título en cotizaciones."),
            new("UnidadMedida", "Unidad de medida", "Select", true, 3, Default: "ZZ", Catalog: "Units"),
            new("AfectacionIGV", "Afectación del IGV", "Select", true, 2, Default: "10", Catalog: "TaxAffectation"),
            new("Modalidad", "Modalidad por defecto", "Select", true, 10, Default: "FIJO", Catalog: "Modality"),
            new("Moneda", "Moneda del precio", "Select", true, 3, Default: "PEN", Catalog: "Currency"),
            new("PrecioReferencial", "Precio referencial", "Money", false, 0, Hint: "Hasta cuatro decimales."),
            new("PrecioIncluyeIGV", "El precio incluye IGV", "Boolean", true, 0, Default: "false"),
            new("AfectoDetraccion", "Afecto a detracción", "Boolean", true, 0, Default: "false"),
            new("CodigoDetraccion", "Código de detracción", "Select", false, 3, Catalog: "Withholding"),
            new("Activo", "Activo", "Boolean", true, 0, Default: "true")
        ], null)
    ];
    public static EntityDefinition? Find(string key) => All.FirstOrDefault(item => item.Key == key);
}
