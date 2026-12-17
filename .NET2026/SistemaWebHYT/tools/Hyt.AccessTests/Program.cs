using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using GestionServicios.Application.Security;
using GestionServicios.Web;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Identity;
using Microsoft.AspNetCore.Mvc.Testing;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.DependencyInjection.Extensions;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Configuration;
using Microsoft.AspNetCore.Mvc.Infrastructure;
using Microsoft.AspNetCore.Mvc.Controllers;
using GestionServicios.Application.Maintenance;
using GestionServicios.Application.Budgets;
using GestionServicios.Application.Payroll;

foreach (var (store, expected) in new[]
{
    ("H11 METRO PASCANA", "H11"),
    ("123-TIENDA NORTE", "123"),
    ("1234 TIENDA SUR", "1234"),
    ("12345 TIENDA LARGA", "12345 TIENDA LARGA"),
    ("METRO PASCANA", "METRO PASCANA")
})
{
    var data = System.Text.Json.JsonSerializer.SerializeToElement(new
    {
        NumeroInterno = "PS 4701",
        TiendaCentroSAPFICO = "D110",
        Revision = new { TiendaNombre = store }
    });
    Check(GestionServicios.Web.ViewModels.Budgets.BudgetPrintModel.Title(new BudgetRecord(data, [], 0))
        == $"H Y T - PPTO PS4701 - D110 {expected}", "Título de presupuesto para " + store);
}

string[] payrollPermissions = ["PROVEEDORES.CONSULTAR", "PROVEEDORES.EDITAR", "PROVEEDORES.CUENTA",
    "COSTOS_PROVEEDOR.CONSULTAR", "COSTOS_PROVEEDOR.EDITAR", "PAGOS_PROVEEDOR.CONSULTAR", "PAGOS_PROVEEDOR.EDITAR",
    "TRABAJADORES.CONSULTAR", "TRABAJADORES.EDITAR", "TRABAJADORES.CUENTA", "VACACIONES.CONSULTAR", "VACACIONES.EDITAR",
    "ASISTENCIA.CONSULTAR", "ASISTENCIA.EDITAR", "PAGOS_PERSONAL.CONSULTAR", "PAGOS_PERSONAL.EDITAR",
    "PAGOS_PERSONAL.CESES", "PAGOS_PERSONAL.CERRAR", "REPORTES_PLANILLAS.CONSULTAR",
    "OBLIGACIONES.CONSULTAR", "OBLIGACIONES.EDITAR"];

if (args.Contains("--browser-host"))
{
    var browserRepository = new TestAccessRepository { LookupDelay=args.Contains("--browser-captcha")?900:0 };
    browserRepository.Account = browserRepository.Account with { Permissions = MaintenanceDefinitions.All.SelectMany(entity => new[] { entity.Permission + ".CONSULTAR", entity.Permission + ".EDITAR" }).Concat(["TIENDAS.CREAR","CONFIGURACION.CONSULTAR","CONFIGURACION.EDITAR","PRESUPUESTOS.CONSULTAR","PRESUPUESTOS.EDITAR","PRESUPUESTOS.CAMBIAR_TIPO","PRESUPUESTOS.ELIMINAR","REPORTES.CONSULTAR","OC_CLIENTE.CONSULTAR","GUIAS.CONSULTAR","CONFIRMACIONES.CONSULTAR","EJECUCION.CONSULTAR","OC_CLIENTE.EDITAR","GUIAS.EDITAR","CONFIRMACIONES.EDITAR","EJECUCION.EDITAR","FACTURADO.CONSULTAR","FACTURADO.EDITAR"]).Distinct().ToArray() };
    if (args.Contains("--browser-confirmation-packet"))
        browserRepository.Account = browserRepository.Account with
        {
            Permissions = [.. browserRepository.Account.Permissions, "OC_CLIENTE.DESCARGAR", "GUIAS.DESCARGAR"]
        };
    if (args.Contains("--browser-administration"))
        browserRepository.Account = browserRepository.Account with
        {
            Permissions = browserRepository.Account.Permissions.Concat(["USUARIOS.CONSULTAR", "USUARIOS.CREAR",
                "USUARIOS.MODIFICAR", "USUARIOS.RESTABLECER", "PERFILES.CONSULTAR", "PERFILES.EDITAR", "AUDITORIA.CONSULTAR"]).ToArray(),
            MustChangePassword = args.Contains("--browser-temporary-password")
        };
    if (args.Contains("--browser-payroll"))
        browserRepository.Account = browserRepository.Account with
        {
            Permissions = browserRepository.Account.Permissions.Concat(payrollPermissions).Distinct().ToArray()
        };
    using var browserFactory = new HytFactory(browserRepository,args.Contains("--browser-captcha"),args.Contains("--browser-captcha")?"":"sitekey-prueba");
    browserFactory.UseKestrel(5198);
    using var browserClient = browserFactory.CreateClient();
    if (args.Contains("--browser-confirmation-packet")) browserFactory.Documents.PacketFixture = true;
    if(args.Contains("--browser-budget-documents")){browserFactory.Budgets.RegisteredDocuments=true;browserFactory.Documents.RichList=true;}
    if(args.Contains("--browser-oc-details"))
    {
        browserFactory.Documents.RichList=true;
        await browserFactory.InvoiceMarks.SaveAsync("browser-test",new(1,new byte[8],Guid.NewGuid(),new DateOnly(2026,11,3),"01","F001","000012A",null,null,false,null),CancellationToken.None);
    }
    var fixturePath = Path.Combine(Path.GetTempPath(), "hyt-maintenance-browser-fixture.json");
    await File.WriteAllTextAsync(fixturePath, System.Text.Json.JsonSerializer.Serialize(new { url = "http://localhost:5198", user = "operador", password = browserRepository.Password }));
    Console.WriteLine("Host de prueba MVC local preparado, sin SQL. Pulsa Enter para cerrar.");
    Console.ReadLine();
    File.Delete(fixturePath);
    return;
}

void ValidateMaintenance(bool condition, string label)
{
    if (!condition) throw new InvalidOperationException(label);
    Console.WriteLine("OK: " + label);
}
if (args.Contains("--listing-reports"))
{
    var access = new TestAccessRepository();
    string[] sourcePermissions = ["PRESUPUESTOS.CONSULTAR", "OC_CLIENTE.CONSULTAR", "GUIAS.CONSULTAR",
        "FACTURADO.CONSULTAR", "CONFIRMACIONES.CONSULTAR", "MATERIALES.CONSULTAR", "TARIFARIOS.CONSULTAR",
        "UNIDADES.CONSULTAR", "FACTORING.CONSULTAR", "COBRANZA.CONSULTAR", "CLIENTES.CONSULTAR", "TIENDAS.CONSULTAR", .. payrollPermissions];
    access.Account = access.Account with { Permissions = [.. sourcePermissions, "REPORTES.IMPRIMIR"] };
    using var reportFactory = new HytFactory(access);
    using var reportClient = reportFactory.CreateClient(new WebApplicationFactoryClientOptions
        { BaseAddress = new Uri("https://localhost"), AllowAutoRedirect = false });
    async Task SignIn()
    {
        var login = await reportClient.GetStringAsync("/Acceso");
        var token = Regex.Match(login, "name=\"__RequestVerificationToken\"[^>]*value=\"([^\"]+)\"");
        using var response = await reportClient.PostAsync("/Acceso", new FormUrlEncodedContent(new Dictionary<string, string>
        {
            ["UserName"] = "operador", ["Password"] = access.Password,
            ["__RequestVerificationToken"] = WebUtility.HtmlDecode(token.Groups[1].Value)
        }));
        ValidateMaintenance(response.StatusCode == HttpStatusCode.Redirect, "Autenticación de reportes");
    }
    await SignIn();
    var paginatedListings = new (string Url, string PageKey, string Filter)[]
    {
        ("/Maestros/materiales?search=acero&active=true&affectedByWithholding=false", "page", "affectedByWithholding=false"),
        ("/Presupuestos?type=INVITACION", "page", "type=INVITACION"),
        ("/Seguimiento/oc-cliente?state=CONFIRMADO", "page", "state=CONFIRMADO"),
        ("/Seguimiento/guias?search=guia", "page", "search=guia"),
        ("/Administracion/Cobranza?buscar=prueba-paginacion&estado=PENDIENTE", "pagina", "estado=PENDIENTE")
    };
    static string LinkFor(string html, string label) =>
        WebUtility.HtmlDecode(Regex.Match(html, $"""<a[^>]*href="([^"]+)"[^>]*>{label}</a>""").Groups[1].Value);
    foreach (var (url, pageKey, filter) in paginatedListings)
    {
        var firstPage = await reportClient.GetStringAsync(url);
        var next = LinkFor(firstPage, "Siguiente");
        ValidateMaintenance(next.Contains($"{pageKey}=2") && next.Contains(filter) && !next.Contains("print="),
            "Siguiente conserva la página y el filtro del listado " + url);
        var secondPage = await reportClient.GetStringAsync(next);
        var previous = LinkFor(secondPage, "Anterior");
        var print = LinkFor(secondPage, "Imprimir listado");
        ValidateMaintenance(previous.Contains($"{pageKey}=1") && previous.Contains(filter) && !previous.Contains("print=") &&
            print.Contains(filter) && print.Contains("print=true") && !print.Contains($"{pageKey}="),
            "Anterior y la impresión son enlaces independientes " + url);
    }
    reportFactory.Documents.RichList = true;
    var november = new DateOnly(2026, 11, 1);
    var payroll = reportFactory.Services.GetRequiredService<IPayrollObligationsRepository>();
    await payroll.SavePolicyAsync("test", new(1, "Aseguradora", "POL-25", "Salud", november,
        november.AddMonths(1), new byte[8], "POR_VENCER", [new(1, "Trabajador"), new(2, "Segundo trabajador")]), default);
    await payroll.SaveObligationAsync("test", new(1, "AFP", "AFP Integra", november,
        120, november.AddDays(29), null, null, new byte[8], "PENDIENTE"), default);
    var routes = new (string Url, string Data, string Preserved)[]
    {
        ("/Presupuestos?search=prueba-reporte&type=INVITACION&from=2026-11-01&to=2026-11-30&page=2", "REPORTE-21", "type=INVITACION"),
        ("/Seguimiento/oc-cliente?search=prueba-reporte&state=EJECUTADO", "Totales por moneda", "state=EJECUTADO"),
        ("/Seguimiento/guias?search=prueba-reporte", "OC-000A/01", "search=prueba-reporte"),
        ("/Planillas/SCTR?estado=POR_VENCER&trabajador=segundo", "Segundo trabajador", "trabajador=segundo"),
        ("/Maestros/materiales?search=prueba-reporte", "Tarifa PEN", "search=prueba-reporte"),
        ("/Planillas/Trabajadores?kind=PLANILLA&active=true", "Trabajador de prueba", "kind=PLANILLA"),
        ("/Planillas/Obligaciones?month=2026-11", "AFP Integra", "month=2026-11"),
        ("/Planillas/PagosProveedores?status=TODOS&search=prueba-reporte", "Documento de sustento / factura", "status=TODOS"),
        ("/Comprobantes/compras?desde=2026-11-01&hasta=2026-11-30&tipo=01&buscar=prueba-reporte&pagina=2",
            "Trabajo vinculado QA", "tipo=01"),
        ("/Comprobantes/ventas?desde=2026-11-01&hasta=2026-11-30&factoring=true&buscar=prueba-reporte&pagina=2",
            "CONF-QA", "factoring=true"),
        ("/Comprobantes/ventas?sinFactoring=true&buscar=prueba-reporte", "Facturas elegibles sin factoring", "sinFactoring=true"),
        ("/Administracion/Detracciones?estado=TODOS&proveedor=prueba&buscar=F001", "F001-123", "proveedor=prueba"),
        ("/Administracion/Factoring?desde=2026-11-01&hasta=2026-11-30&buscar=prueba-reporte&estado=ACEPTADO", "REF-QA", "estado=ACEPTADO")
    };
    foreach (var route in routes)
    {
        var listing = await reportClient.GetStringAsync(route.Url);
        var button = Regex.Match(listing, "<a[^>]*>Imprimir (?:listado|planificación)</a>").Value;
        var href = WebUtility.HtmlDecode(Regex.Match(button, "href=\"([^\"]+)\"").Groups[1].Value);
        ValidateMaintenance(href.Contains(route.Preserved) && href.Contains("print=true") && !href.Contains("page=") && !href.Contains("pagina=") &&
            button.Contains("target=\"_blank\""), "Enlace con filtros " + route.Url);
        var report = WebUtility.HtmlDecode(await reportClient.GetStringAsync(href));
        ValidateMaintenance(report.Contains("data-report-print") && report.Contains("data-report-csv") &&
            report.Contains(route.Data), "Reporte HTML " + route.Url);
        if (route.Url.StartsWith("/Administracion/Factoring", StringComparison.Ordinal))
        {
            ValidateMaintenance(listing.Contains("value=\"ACEPTADO\" selected=\"selected\"") &&
                report.Contains("Estado: Aceptado") && report.Contains("<td>Aceptado</td>"),
                "Factoring conserva el filtro de estado y muestra el estado de cada lote al imprimir");
            var closed = await reportClient.GetStringAsync(href.Replace("ACEPTADO", "CERRADO", StringComparison.Ordinal));
            ValidateMaintenance(!closed.Contains("REF-QA"), "Factoring excluye los lotes de otro estado");
        }
        if (route.Url.StartsWith("/Administracion/Detracciones", StringComparison.Ordinal))
        {
            ValidateMaintenance(listing.Contains("<th>Detracción</th><th>Nombre de la detracción</th><th>%</th>") &&
                listing.Contains("<td>Servicios de prueba</td>") && listing.Contains("<td>4%</td>") &&
                !listing.Contains("<th>Último pago</th>"), "Listado de detracciones muestra nombre y porcentaje y retira Último pago");
            ValidateMaintenance(report.Contains("<td>Servicios de prueba</td>") && report.Contains("<td>4%</td>"),
                "Reporte de detracciones muestra nombre y porcentaje");
        }
        if (route.Url.StartsWith("/Presupuestos", StringComparison.Ordinal))
            ValidateMaintenance(report.Contains("21 registros") && report.Contains("REPORTE-1<") && report.Contains("REPORTE-21"),
                "Se imprimen la primera y la última página de presupuestos");
        if (route.Url.StartsWith("/Comprobantes/", StringComparison.Ordinal))
            ValidateMaintenance(report.Contains("21 registros") && report.Contains("FQA1-1<") && report.Contains("FQA1-21") &&
                report.Contains("<td>PEN</td>") && report.Contains("<td>USD</td>"),
                "Se incluyen ambas páginas de comprobantes y se distinguen las monedas");
    }
    var directoryReports = new (string Url, string LastRecord, string[] RequiredData)[]
    {
        ("/Proveedores", "20000000021", ["Banco de abonos", "000012345", "00012345678901234567", "00012345678"]),
        ("/Maestros/clientes", "DIR-021", ["000SAP-DIRECTORIO", "20000000021", "Enlaces para documentos", "https://example.com/documentos", "Registrado por"]),
        ("/Maestros/tiendas", "DIR-021", ["FICO-0021", "Zona centro", "CLI-000099", "150101", "Actualizado por"]),
        ("/Maestros/contactos", "DIR-021", ["000210021", "Supervisor", "contacto21@example.com", "Tienda de prueba", "Centro SAP FICO", "FICO-0021", "Registrado por"])
    };
    foreach (var (url, lastRecord, requiredData) in directoryReports)
    {
        var parent = url.EndsWith("/tiendas", StringComparison.Ordinal) ? "&parentId=5" : "";
        var list = await reportClient.GetStringAsync(url + "?search=directorio-reportes&page=2" + parent);
        if (url is "/Maestros/tiendas" or "/Maestros/contactos")
            ValidateMaintenance(list.Contains("Centro SAP FICO") && list.Contains("FICO-0021"), "El listado muestra el centro SAP FICO de la tienda " + url);
        var href = LinkFor(list, "Imprimir listado");
        ValidateMaintenance(href.Contains("search=directorio-reportes") && href.Contains("print=true") &&
            !href.Contains("page=") && (parent.Length == 0 || href.Contains("parentId=5")),
            "La impresión de maestro conserva el filtro y omite la página " + url);
        var html = WebUtility.HtmlDecode(await reportClient.GetStringAsync(href));
        ValidateMaintenance(html.Contains("21 registros") && html.Contains(lastRecord) &&
            requiredData.All(value => html.Contains(value)) && html.Contains("data-report-print") && html.Contains("data-report-csv"),
            "El reporte de maestro contiene la ficha completa y las 21 filas " + url);
        if (parent.Length > 0)
            ValidateMaintenance(reportFactory.Maintenance.LastParentId == 5, "La impresión respeta el cliente que filtra las tiendas");
    }
    access.Account = access.Account with { Permissions = [.. sourcePermissions.Where(permission => permission != "PROVEEDORES.CUENTA"), "REPORTES.IMPRIMIR"] };
    var supplierPrintRestricted = WebUtility.HtmlDecode(await reportClient.GetStringAsync("/Proveedores?search=directorio-reportes&print=true"));
    ValidateMaintenance(supplierPrintRestricted.Contains("****2345") && !supplierPrintRestricted.Contains("00012345678") &&
        !supplierPrintRestricted.Contains("Número de cuenta"), "Imprimir proveedores sin permiso bancario conserva solo la cuenta enmascarada");

    access.Account = access.Account with { Permissions = sourcePermissions };
    foreach (var (url, _, _) in directoryReports)
    {
        using var deniedDirectoryPrint = await reportClient.GetAsync(url + "?print=true");
        ValidateMaintenance(!(await reportClient.GetStringAsync(url)).Contains("Imprimir listado") &&
            deniedDirectoryPrint.StatusCode is HttpStatusCode.Forbidden or HttpStatusCode.Redirect,
            "El reporte de maestro exige permiso de impresión " + url);
    }
    using var deniedPrint = await reportClient.GetAsync("/Presupuestos?print=true");
    var listingWithoutPermission = await reportClient.GetStringAsync("/Presupuestos");
    ValidateMaintenance(!listingWithoutPermission.Contains("Imprimir listado") &&
        (deniedPrint.StatusCode == HttpStatusCode.Forbidden || deniedPrint.Headers.Location?.OriginalString.StartsWith("/Denegado?", StringComparison.Ordinal) == true ||
            deniedPrint.Headers.Location?.OriginalString.Contains("/Denegado", StringComparison.Ordinal) == true), "Sin permiso de impresión no se puede abrir el reporte");
    return;
}

var netLine = BudgetAmounts.Calculate(2, 100, "PEN", "SIN_IGV", "PEN", "SIN_IGV", 0.18m);
ValidateMaintenance(netLine.UnitPrice == 100 && netLine.Net == 200 && netLine.Tax == 36 && netLine.Total == 236, "Presupuesto SIN IGV calcula base, impuesto y total por partida");
var grossLine = BudgetAmounts.Calculate(2, 118, "PEN", "CON_IGV", "PEN", "CON_IGV", 0.18m);
ValidateMaintenance(grossLine.Net == 200 && grossLine.Tax == 36 && grossLine.Total == 236, "Precio CON IGV no vuelve a sumar impuesto");
var convertedLine = BudgetAmounts.Calculate(1, 118, "PEN", "CON_IGV", "PEN", "SIN_IGV", 0.18m);
ValidateMaintenance(convertedLine.UnitPrice == 100 && convertedLine.Total == 118, "Conversión entre tratamientos IGV mantiene importes equivalentes");
var missingPrice = BudgetAmounts.Calculate(1, null, "USD", "SIN_IGV", "USD", "SIN_IGV", 0.18m);
ValidateMaintenance(missingPrice.Total is null && !BudgetAmounts.Sum([missingPrice]).Complete, "USD ausente deja el presupuesto incompleto sin convertirlo en cero");
ValidateMaintenance(BudgetAmounts.Calculate(1, 0.03m, "PEN", "SIN_IGV", "PEN", "SIN_IGV", 0.18m).Tax == 0.01m && BudgetAmounts.Sum([netLine, convertedLine]).Total == 354, "Redondeo comercial a dos decimales y suma de partidas");
var rejectedDecimals = false;
try { BudgetAmounts.Calculate(1.001m, 1, "PEN", "SIN_IGV", "PEN", "SIN_IGV", 0.18m); } catch (ArgumentException) { rejectedDecimals = true; }
ValidateMaintenance(rejectedDecimals, "Cantidad con más de dos decimales se rechaza");
var rejectedCurrency = false;
try { BudgetAmounts.Calculate(1, 10, "PEN", "SIN_IGV", "USD", "SIN_IGV", 0.18m); } catch (ArgumentException) { rejectedCurrency = true; }
ValidateMaintenance(rejectedCurrency, "Cambio de moneda exige revalorizar y no aplica tipo de cambio automático");
var materialDefinition = MaintenanceDefinitions.Find("materiales")!;
var materialFields = new Dictionary<string, string?>
{
    ["CodigoInterno"] = "0001-A", ["Posicion"] = "1,148", ["Descripcion"] = "Servicio", ["UnidadMedidaId"] = "1", ["Activo"] = "true"
};
var materialInput = MaintenanceInput.Validate(materialDefinition, materialFields, null, null, [1, 2, 1]);
ValidateMaintenance(materialInput.Issues.Count == 0 && !materialInput.Payload.Contains("0001-A") && materialInput.Payload.Contains("[1,2]") && materialInput.Payload.Contains("\"Posicion\":1148"), "Material ignora código interno enviado y conserva zonas sin duplicados");
ValidateMaintenance(MaintenanceInput.Validate(materialDefinition, materialFields, 1, "inválida", []).Issues.Count > 0, "Edición rechaza versión de concurrencia inválida");
var priceDefinition = MaintenanceDefinitions.Find("partidas-tarifario")!;
var priceFields = new Dictionary<string, string?>
{
    ["VersionId"] = "1", ["MaterialId"] = "2", ["CodigoMoneda"] = "PEN", ["CodigoTipoIGV"] = "SIN_IGV", ["PrecioPEN"] = "12.12", ["Activo"] = "true"
};
var priceInput = MaintenanceInput.Validate(priceDefinition, priceFields, null, null, []);
ValidateMaintenance(priceInput.Issues.Count == 0 && priceInput.Payload.Contains("\"PrecioUSD\":null"), "Precio USD ausente se conserva como nulo");
priceFields["PrecioPEN"] = "12.123";
ValidateMaintenance(MaintenanceInput.Validate(priceDefinition, priceFields, null, null, []).Issues.Any(issue => issue.Field == "PrecioPEN"), "Precio con más de dos decimales requiere corrección");
priceFields["PrecioPEN"] = "-1";
ValidateMaintenance(MaintenanceInput.Validate(priceDefinition, priceFields, null, null, []).Issues.Any(issue => issue.Field == "PrecioPEN"), "Precio negativo rechazado");
var clientFields = new Dictionary<string, string?> { ["Codigo"] = "C1", ["TipoEntidad"] = "NATURAL", ["Activo"] = "true", ["UrlCargaDocumentos"] = "javascript:alert(1)" };
var clientIssues = MaintenanceInput.Validate(MaintenanceDefinitions.Find("clientes")!, clientFields, null, null, [], [new(){Description="Portal",Url="javascript:alert(1)"}]).Issues;
ValidateMaintenance(clientIssues.Any(issue => issue.Field == "Nombres") && clientIssues.Any(issue => issue.Field == "Apellidos") && clientIssues.Any(issue => issue.Field == "DocumentLinks[0].Url"), "Cliente natural exige nombres y rechaza enlace ejecutable");

clientFields["UrlCargaDocumentos"]="";clientFields["Nombres"]="Ana";clientFields["Apellidos"]="Pérez";clientFields["TipoIdentificacion"]="CE";clientFields["NumeroIdentificacion"]="CE123456";clientFields["RazonSocial"]="No guardar";
var naturalClient=MaintenanceInput.Validate(MaintenanceDefinitions.Find("clientes")!,clientFields,null,null,[]);
ValidateMaintenance(naturalClient.Issues.Count==0&&naturalClient.Payload.Contains("\"RazonSocial\":null"),"Natural admite CE y descarta razón social");
clientFields["TipoIdentificacion"]="RUC";
ValidateMaintenance(!MaintenanceInput.Validate(MaintenanceDefinitions.Find("clientes")!,clientFields,null,null,[]).Issues.Any(issue=>issue.Field=="TipoIdentificacion"),"Tipo oculto no valida documentos de persona natural");
clientFields["TipoEntidad"]="JURIDICA";
clientFields["NumeroIdentificacion"]="20109072177.00";
ValidateMaintenance(MaintenanceInput.Validate(MaintenanceDefinitions.Find("clientes")!,clientFields,null,null,[]).Issues.Any(issue=>issue.Field=="NumeroIdentificacion"),"El RUC rechaza decimales");
clientFields["NumeroIdentificacion"]="20109072177";
var legalClient=MaintenanceInput.Validate(MaintenanceDefinitions.Find("clientes")!,clientFields,null,null,[]);
ValidateMaintenance(legalClient.Issues.Count==0&&legalClient.Payload.Contains("\"Nombres\":null")&&legalClient.Payload.Contains("\"Apellidos\":null"),"Jurídica admite RUC y descarta nombres y apellidos");
clientFields["TipoIdentificacion"]="DNI";
ValidateMaintenance(!MaintenanceInput.Validate(MaintenanceDefinitions.Find("clientes")!,clientFields,null,null,[]).Issues.Any(issue=>issue.Field=="TipoIdentificacion"),"Tipo oculto no valida documentos de persona jurídica");
clientFields["TipoIdentificacion"]="RUC";clientFields["NumeroIdentificacion"]="";
ValidateMaintenance(MaintenanceInput.Validate(MaintenanceDefinitions.Find("clientes")!,clientFields,null,null,[]).Issues.Any(issue=>issue.Field=="NumeroIdentificacion"),"Cliente exige número de documento");

var repository = new TestAccessRepository();
using var factory = new HytFactory(repository);
using var client = factory.CreateClient(new WebApplicationFactoryClientOptions { BaseAddress = new Uri("https://localhost"), AllowAutoRedirect = false });
void Check(bool condition, string label) { if (!condition) throw new InvalidOperationException(label); Console.WriteLine("OK: " + label); }
async Task<string> Token(string path)
{
    var html = await client.GetStringAsync(path);
    var input = Regex.Match(html, "<input[^>]*name=\"__RequestVerificationToken\"[^>]*>").Value;
    return WebUtility.HtmlDecode(Regex.Match(input, "value=\"([^\"]+)\"").Groups[1].Value);
}
async Task<HttpResponseMessage> Login(string name, string password, string? returnUrl = null)
{
    var token = await Token("/Acceso");
    return await client.PostAsync("/Acceso", new FormUrlEncodedContent(new Dictionary<string, string>
    { ["UserName"] = name, ["Password"] = password, ["ReturnUrl"] = returnUrl ?? "/", ["__RequestVerificationToken"] = token }));
}

Check((await client.GetAsync("/")).StatusCode == HttpStatusCode.Redirect, "Inicio privado redirige al acceso");
Check((await client.GetAsync("/Utilitario/UnirPdf")).StatusCode == HttpStatusCode.Redirect,
    "Unir PDF requiere una sesión de HYT");
var loginHtml = await client.GetStringAsync("/Acceso");
Check(loginHtml.Contains("HYT") && loginHtml.Contains("autocomplete=\"current-password\""), "Acceso HYT y campos identificados");
Check((await client.PostAsync("/Acceso", new FormUrlEncodedContent(new Dictionary<string, string> { ["UserName"] = "operador", ["Password"] = repository.Password }))).StatusCode == HttpStatusCode.BadRequest, "POST sin antifalsificación rechazado");
var unknown = await Login("no-existe", "incorrecta");
Check(WebUtility.HtmlDecode(await unknown.Content.ReadAsStringAsync()).Contains("No se pudo iniciar sesión"), "Usuario desconocido recibe error genérico");
var bad = await Login("operador", "incorrecta");
Check(WebUtility.HtmlDecode(await bad.Content.ReadAsStringAsync()).Contains("No se pudo iniciar sesión") && repository.Failures == 1, "Contraseña incorrecta registra intento fallido");
repository.Account = repository.Account with { Active = false };
Check(WebUtility.HtmlDecode(await (await Login("operador", repository.Password)).Content.ReadAsStringAsync()).Contains("No se pudo iniciar sesión"), "Cuenta desactivada no puede entrar");
var lockoutEnd = DateTimeOffset.UtcNow.AddMinutes(15);
repository.Account = repository.Account with { Active = true, LockoutEnd = lockoutEnd };
var locked = await Login("operador", repository.Password);
var lockedHtml = WebUtility.HtmlDecode(await locked.Content.ReadAsStringAsync());
var lockoutEndPeru = lockoutEnd.ToOffset(TimeSpan.FromHours(-5)).ToString("dd/MM/yyyy HH:mm", System.Globalization.CultureInfo.GetCultureInfo("es-PE"));
Check(lockedHtml.Contains("Tu cuenta está bloqueada temporalmente") && lockedHtml.Contains(lockoutEndPeru) &&
    (await client.GetAsync("/")).StatusCode == HttpStatusCode.Redirect, "Cuenta bloqueada recibe el aviso con hora de Perú y no inicia sesión");
using (var scope = factory.Services.CreateScope())
{
    var accessService = scope.ServiceProvider.GetRequiredService<GestionServicios.Web.Security.AccessService>();
    var lockedWithWrongPassword = await accessService.SignInAsync("operador", "incorrecta", CancellationToken.None);
    Check(!lockedWithWrongPassword.Succeeded && lockedWithWrongPassword.LockedUntil is null,
        "Contraseña incorrecta no revela el bloqueo de la cuenta");
}
repository.Account = repository.Account with { LockoutEnd = DateTimeOffset.UtcNow.AddMinutes(-1) };
var success = await Login("operador", repository.Password, "https://externo.example/");
Check(success.StatusCode == HttpStatusCode.Redirect && success.Headers.Location?.OriginalString == "/", "Acceso válido y rechazo de retorno externo");
Check(success.Headers.GetValues("Set-Cookie").Any(value => value.Contains("__Host-Hyt.Session") && value.Contains("secure", StringComparison.OrdinalIgnoreCase) && value.Contains("httponly", StringComparison.OrdinalIgnoreCase)), "Cookie segura, privada y con prefijo Host");
var home = await client.GetAsync("/");
var homeHtml = await home.Content.ReadAsStringAsync();
Check(home.StatusCode == HttpStatusCode.OK && homeHtml.Contains("/modulo/clientes"), "Sesión válida abre inicio y menú permitido");
Check(!homeHtml.Contains("Usuarios y permisos"), "Menú omite opción sin permiso");
var pdfUtility = await client.GetStringAsync("/Utilitario/UnirPdf");
Check(homeHtml.Contains(">Utilitario</p>") && homeHtml.Contains("/Utilitario/UnirPdf") &&
    pdfUtility.Contains("type=\"file\"") && pdfUtility.Contains("multiple") &&
    pdfUtility.Contains("Unir y descargar"), "La sesión de HYT abre Unir PDF desde Utilitario");
var pdfLibLicense = await client.GetStringAsync("/vendor/pdf-lib/pdf-lib.LICENSE.txt");
Check(pdfLibLicense.Contains("MIT License") && pdfLibLicense.Contains("Andrew Dillon"),
    "La licencia de pdf-lib se publica junto con la biblioteca");
var deniedResponse = await client.GetAsync("/modulo/usuarios");
var denied = await deniedResponse.Content.ReadAsStringAsync();
Check(deniedResponse.StatusCode == HttpStatusCode.Forbidden && denied.Contains("Acceso restringido") && !denied.Contains("Módulo en preparación"), "Ruta de módulo sin permiso no muestra contenido protegido");
repository.Account = repository.Account with { Active = false };
Check((await client.GetAsync("/")).StatusCode == HttpStatusCode.Redirect, "Desactivación invalida sesión existente en siguiente solicitud");
repository.Account = repository.Account with { Active = true };
await Login("operador", repository.Password);
repository.Account = repository.Account with { SecurityStamp = Guid.NewGuid().ToString("N") };
Check((await client.GetAsync("/")).StatusCode == HttpStatusCode.Redirect, "Cambio de sello invalida sesión existente");
await Login("operador", repository.Password);
Check((await client.GetAsync("/Salir")).StatusCode == HttpStatusCode.OK && (await client.GetAsync("/")).StatusCode == HttpStatusCode.OK, "GET de salida solicita confirmación y no cierra sesión");
var logoutToken = await Token("/Salir");
var logout = await client.PostAsync("/Salir", new FormUrlEncodedContent(new Dictionary<string, string> { ["__RequestVerificationToken"] = logoutToken }));
Check(logout.StatusCode == HttpStatusCode.Redirect && repository.Logouts == 1, "Cierre POST registrado en auditoría");
Check((await client.GetAsync("/")).StatusCode == HttpStatusCode.Redirect, "Sesión cerrada ya no accede al inicio");
await Login("operador", repository.Password);
repository.Account = repository.Account with { Permissions = [] };
Check(!(await client.GetStringAsync("/")).Contains("Clientes y tiendas"), "Permiso retirado desaparece en la siguiente solicitud");
repository.Unavailable = true;
Check((await client.GetAsync("/")).StatusCode == HttpStatusCode.Redirect, "Fallo del repositorio rechaza una sesión existente");
repository.Unavailable = false;
await Login("operador", repository.Password);
factory.Clock.Advance(TimeSpan.FromHours(8) + TimeSpan.FromMinutes(1));
Check((await client.GetAsync("/")).StatusCode == HttpStatusCode.Redirect, "Límite absoluto de ocho horas invalida la sesión");
Check(factory.Services.GetRequiredService<IActionDescriptorCollectionProvider>().ActionDescriptors.Items.All(item => item is ControllerActionDescriptor), "Todas las acciones activas pertenecen a controladores MVC");
Check(!homeHtml.Contains("_framework/blazor") && !homeHtml.Contains("blazor.web.js"), "Las vistas no cargan el runtime Blazor");
var gridHtml = WebUtility.HtmlDecode(await client.GetStringAsync("/__tests/parts/grid"));
Check(gridHtml.Contains("20 por página") && gridHtml.Contains("page=2") && gridHtml.Contains("Search=buscar"), "Grilla MVC conserva filtros y página SQL de 20");
var rawGrid = await client.GetStringAsync("/__tests/parts/grid");
Check(!rawGrid.Contains("<prueba>"), "La grilla codifica datos de texto sin inyectar HTML");
var dateHtml = await client.GetStringAsync("/__tests/parts/date");
Check(dateHtml.Contains("type=\"date\"") && dateHtml.Contains("value=\"2026-11-03\"") && dateHtml.Contains("name=\"Fecha\""), "Fecha MVC conserva nombre y valor ISO para el controlador");
var filterHtml = await client.GetStringAsync("/__tests/parts/filters");
Check(filterHtml.Contains("name=\"Search\"") && filterHtml.Contains("name=\"From\"") && filterHtml.Contains("name=\"To\""), "Filtros MVC envían búsqueda y rango de fechas");
var traceHtml = WebUtility.HtmlDecode(await client.GetStringAsync("/__tests/parts/trace"));
Check(traceHtml.Contains("03/11/2026 13:30") && traceHtml.Contains("Sin actualizaciones"), "Auditoría MVC muestra fecha y hora de Perú");
var viewHtml = await client.GetStringAsync("/__tests/parts/view");
Check(viewHtml.Contains("<fieldset disabled") && !viewHtml.Contains("type=\"submit\""), "Ficha MVC de consulta no ofrece guardar ni editar campos");
var modalHtml = await client.GetStringAsync("/__tests/parts/modal");
Check(modalHtml.Contains("<dialog") && modalHtml.Contains("data-hyt-close"), "Ayuda MVC usa popup común accesible");
var securityRepository = new TestAccessRepository();
using var securityFactory = new HytFactory(securityRepository);
using var securityClient = securityFactory.CreateClient(new WebApplicationFactoryClientOptions
{
    BaseAddress = new Uri("https://localhost"), AllowAutoRedirect = false
});
async Task<string> SecurityToken(string path)
{
    var html = await securityClient.GetStringAsync(path);
    var input = Regex.Match(html, "<input[^>]*name=\"__RequestVerificationToken\"[^>]*>").Value;
    return WebUtility.HtmlDecode(Regex.Match(input, "value=\"([^\"]+)\"").Groups[1].Value);
}
securityRepository.Account = securityRepository.Account with
{
    MustChangePassword = true, SecurityStamp = Guid.NewGuid().ToString("N"), Permissions = ["CLIENTES.CONSULTAR", "CLIENTES.CREAR"]
};
var temporary = await securityClient.PostAsync("/Acceso", new FormUrlEncodedContent(new Dictionary<string, string>
{
    ["__RequestVerificationToken"] = await SecurityToken("/Acceso"), ["UserName"] = "operador",
    ["Password"] = securityRepository.Password, ["ReturnUrl"] = "/Maestros/clientes"
}));
Check(temporary.Headers.Location?.OriginalString == "/Cuenta/CambiarClave", "Contraseña temporal ignora retorno a módulo y exige cambio");
using (var navigation = new HttpRequestMessage(HttpMethod.Get, "/Maestros/clientes"))
{
    navigation.Headers.Accept.ParseAdd("text/html");
    Check((await securityClient.SendAsync(navigation)).Headers.Location?.OriginalString == "/Cuenta/CambiarClave",
        "Navegación directa queda restringida al cambio de contraseña");
}
Check((await securityClient.GetAsync("/Seguimiento/guias/Archivos/1?download=true")).StatusCode == HttpStatusCode.Forbidden,
    "Sesión temporal no puede obtener adjuntos por URL directa");
Check((await securityClient.PostAsync("/Maestros/clientes/Guardar", new FormUrlEncodedContent([]))).StatusCode == HttpStatusCode.Forbidden,
    "Sesión temporal no ejecuta operaciones de negocio");
Check((await securityClient.GetAsync("/hyt-theme.css")).StatusCode == HttpStatusCode.OK, "El formulario usa estilos públicos de HYT");
var passwordPage = await securityClient.GetStringAsync("/Cuenta/CambiarClave");
Check(!passwordPage.Contains("name=\"CurrentPassword\"") && passwordPage.Contains("name=\"NewPassword\""),
    "Primer ingreso solicita contraseña nueva y confirmación");
async Task<HttpResponseMessage> ChangePassword(string next, string? current = null, string? confirm = null) =>
    await securityClient.PostAsync("/Cuenta/CambiarClave", new FormUrlEncodedContent(new Dictionary<string, string>
    {
        ["__RequestVerificationToken"] = await SecurityToken("/Cuenta/CambiarClave"), ["NewPassword"] = next,
        ["ConfirmPassword"] = confirm ?? next, ["CurrentPassword"] = current ?? ""
    }));
Check((await ChangePassword(securityRepository.Password)).StatusCode == HttpStatusCode.OK && securityRepository.Account.MustChangePassword,
    "No se puede reutilizar la contraseña temporal");
var newPassword = Guid.NewGuid().ToString("N");
Check((await ChangePassword(newPassword, confirm: "diferente")).StatusCode == HttpStatusCode.OK && securityRepository.Account.MustChangePassword,
    "La confirmación debe coincidir");
Check((await ChangePassword(newPassword)).Headers.Location?.OriginalString == "/" && !securityRepository.Account.MustChangePassword,
    "Cambio obligatorio renueva la sesión y libera el acceso");
var createOnly = await securityClient.GetAsync("/Maestros/clientes/Nuevo");
var editDenied = await securityClient.GetAsync("/Maestros/clientes/1/Editar");
Check(createOnly.StatusCode == HttpStatusCode.OK &&
    (editDenied.StatusCode == HttpStatusCode.Forbidden || editDenied.Headers.Location?.OriginalString.Contains("/Denegado", StringComparison.Ordinal) == true),
    "Permiso para crear muestra el formulario nuevo e impide editar");
Check((await ChangePassword(Guid.NewGuid().ToString("N"), "incorrecta")).StatusCode == HttpStatusCode.OK,
    "Cambio voluntario requiere la contraseña actual correcta");
Check((await ChangePassword(Guid.NewGuid().ToString("N"), newPassword)).Headers.Location?.OriginalString == "/",
    "Usuario de consulta puede cambiar su propia contraseña");
securityRepository.Account = securityRepository.Account with { Permissions = ["USUARIOS.CONSULTAR", "USUARIOS.CREAR", "USUARIOS.MODIFICAR", "PERFILES.CONSULTAR", "PERFILES.EDITAR", "AUDITORIA.CONSULTAR"] };
Check((await securityClient.GetAsync("/modulo/usuarios")).Headers.Location?.OriginalString == "/Administracion/Usuarios",
    "Menú de administración abre el listado de usuarios");
var userForm = WebUtility.HtmlDecode(await securityClient.GetStringAsync("/Administracion/Usuarios/Nuevo"));
Check(userForm.Contains("Contraseña temporal") && userForm.Contains("Perfil de acceso") && userForm.Contains("data-security-copy"),
    "Alta muestra datos y controles de contraseña temporal");
var roleForm = WebUtility.HtmlDecode(await securityClient.GetStringAsync("/Administracion/Perfiles/consulta/Duplicar"));
Check(roleForm.Contains("Copia de Consulta") && roleForm.Contains("data-security-module") && roleForm.Contains("Guardar perfil"),
    "Duplicación abre un nuevo perfil con casillas de permisos");
var menuOptions = GestionServicios.Web.Navigation.HytMenu.Items;
var profileSections = GestionServicios.Web.ViewModels.Security.ProfilePermissions.Sections(
    menuOptions.Select(item => System.Text.Json.JsonSerializer.SerializeToElement(new { Codigo = item.Permission })));
Check(profileSections.SelectMany(section => section.Modules).Select(module => module.Name).SequenceEqual(menuOptions.Select(option => option.Label)) &&
    profileSections.SelectMany(section => section.Modules).SelectMany(module => module.Permissions).Distinct().Count() ==
        menuOptions.Select(option => option.Permission).Distinct().Count(),
    "Perfiles conserva las opciones y el orden del menú con una casilla por permiso compartido");
var auditRepository = (TestSecurityAdministration)securityFactory.Services.GetRequiredService<ISecurityAdministrationRepository>();
var priorSecurityPermissions = securityRepository.Account.Permissions;
auditRepository.UserLockedUntil = DateTimeOffset.UtcNow.AddMinutes(10);
foreach (var editable in new[] { true, false })
{
    securityRepository.Account = securityRepository.Account with
    {
        Permissions = editable
            ? ["USUARIOS.CONSULTAR","USUARIOS.MODIFICAR","USUARIOS.DESBLOQUEAR"]
            : ["USUARIOS.CONSULTAR","USUARIOS.DESBLOQUEAR"]
    };
    var list = await securityClient.GetStringAsync("/Administracion/Usuarios");
    var url = ConsultLink(list);
    Check(url == "/Administracion/Usuarios/test-account" + (editable ? "/Editar" : "") &&
        Regex.Matches(list, ">Consultar</a>").Count == 1 && !Regex.IsMatch(list, ">(Ver|Editar)</a>"),
        "Usuarios ofrece solo Consultar y abre la ficha según el permiso");
    var user = WebUtility.HtmlDecode(await securityClient.GetStringAsync(url));
    Check(user.Contains("Guardar usuario") == editable && user.Contains("Acceso a HYT") &&
        user.Contains("Desbloquear acceso"), "Acceso a HYT muestra Desbloquear acceso en la ficha autorizada");
}
securityRepository.Account = securityRepository.Account with { Permissions = ["USUARIOS.CONSULTAR","USUARIOS.MODIFICAR"] };
Check(!(await securityClient.GetStringAsync("/Administracion/Usuarios/test-account/Editar")).Contains("Desbloquear acceso"),
    "La ficha oculta Desbloquear acceso si el perfil no tiene permiso");
securityRepository.Account = securityRepository.Account with { Permissions = priorSecurityPermissions };
auditRepository.UserLockedUntil = null;
var auditFilters = await securityClient.GetStringAsync("/Administracion/Auditoria?entity=Presupuesto&eventAction=GENERAR_IMPRESION");
Check(auditRepository.LastAuditFilter == ("Presupuesto", "GENERAR_IMPRESION") &&
    Regex.IsMatch(auditFilters, "<option value=\"GENERAR_IMPRESION\"[^>]* selected") &&
    !auditFilters.Contains("value=\"Index\""), "Auditoría conserva la acción elegida sin confundirla con la ruta MVC");
await securityClient.GetStringAsync("/Administracion/Auditoria?entity=PresupuestoRevision&action=CAMBIAR_ESTADO");
Check(auditRepository.LastAuditFilter == ("Presupuesto", "CAMBIAR_ESTADO"), "Auditoría conserva enlaces anteriores");
using (var auditRequest = new HttpRequestMessage(HttpMethod.Get, "/Administracion/Auditoria/1"))
{
    auditRequest.Headers.Add("X-Requested-With", "XMLHttpRequest");
    var audit = WebUtility.HtmlDecode(await (await securityClient.SendAsync(auditRequest)).Content.ReadAsStringAsync());
    Check(audit.Contains("Detalle de auditoría") && audit.Contains("Ana") && audit.Contains("María") &&
        !audit.Contains("secreto-fixture") && !audit.Contains("PasswordHash"), "Popup de auditoría muestra diferencias sin datos sensibles");
}
Console.WriteLine("Pruebas MVC de acceso y parciales completadas sin SQL Server.");

using var maintenanceFactory = new HytFactory(repository);
using var maintenanceClient = maintenanceFactory.CreateClient(new WebApplicationFactoryClientOptions { BaseAddress = new Uri("https://localhost"), AllowAutoRedirect = false });
async Task<string> MaintenanceToken(string path)
{
    var html = await maintenanceClient.GetStringAsync(path);
    var input = Regex.Match(html, "<input[^>]*name=\"__RequestVerificationToken\"[^>]*>").Value;
    return WebUtility.HtmlDecode(Regex.Match(input, "value=\"([^\"]+)\"").Groups[1].Value);
}
repository.Account = repository.Account with { Permissions = ["CLIENTES.CONSULTAR", "CLIENTES.EDITAR", "TARIFARIOS.CONSULTAR", "TARIFARIOS.EDITAR"] };
await maintenanceClient.PostAsync("/Acceso", new FormUrlEncodedContent(new Dictionary<string,string> { ["UserName"] = "operador", ["Password"] = repository.Password, ["__RequestVerificationToken"] = await MaintenanceToken("/Acceso") }));
var contactGrid = await maintenanceClient.GetStringAsync("/Maestros/contactos");
Check(contactGrid.Contains("<th scope=\"col\">Cliente</th>") && contactGrid.Contains("<th scope=\"col\">Tienda</th>") &&
    contactGrid.Contains("Tienda de prueba"), "Contactos muestra Cliente y Tienda en columnas separadas");
var contactForm = await maintenanceClient.GetStringAsync("/Maestros/contactos/Nuevo");
Check(contactForm.Contains("<select id=\"field-Cargo\"") &&
    contactForm.Contains("value=\"COORDINADOR\">COORDINADOR</option>") &&
    contactForm.Contains("value=\"ENCARGADO\">ENCARGADO</option>") &&
    !contactForm.Contains("<input id=\"field-Cargo\""), "Contacto usa un selector de cargo con las dos opciones");
var masterList = await maintenanceClient.GetStringAsync("/Maestros/clientes?search=abc&page=2");
Check(masterList.Contains("0001-A") && !masterList.Contains("<script>prueba</script>") && masterList.Contains("returnUrl=") && maintenanceFactory.Maintenance.LastPage == 2 && maintenanceFactory.Maintenance.LastSearch == "abc", "Listado real envía búsqueda/página al repositorio y conserva retorno seguro");
string ConsultLink(string html) => WebUtility.HtmlDecode(Regex.Match(html,
    """<a(?=[^>]*data-hyt-record-action="consult")[^>]*href="([^"]+)"[^>]*>Consultar</a>""").Groups[1].Value);
var clientConsult = ConsultLink(masterList);
Check(clientConsult.StartsWith("/Maestros/clientes/1/Editar?", StringComparison.Ordinal) &&
    Regex.Matches(masterList, """>Consultar</a>""").Count == 1 && !Regex.IsMatch(masterList, ">(Ver|Editar)</a>"),
    "Clientes tiene una sola acción Consultar que abre el modo editable");
var editableClient = await maintenanceClient.GetStringAsync(clientConsult);
Check(editableClient.Contains("Guardar registro") && editableClient.Contains("page=2") && editableClient.Contains("search=abc"),
    "Consultar cliente conserva los filtros al volver y abre la ficha lista para guardar");
var editableMasterAccount = repository.Account;
repository.Account = editableMasterAccount with { Permissions = ["CLIENTES.CONSULTAR"] };
var readOnlyClientLink = ConsultLink(await maintenanceClient.GetStringAsync("/Maestros/clientes"));
Check(readOnlyClientLink.StartsWith("/Maestros/clientes/1?", StringComparison.Ordinal) &&
    !(await maintenanceClient.GetStringAsync(readOnlyClientLink)).Contains("Guardar registro"),
    "Consultar un maestro sin permiso de edición abre la ficha de solo lectura");
repository.Account = editableMasterAccount;
var previousMasterAccount = repository.Account;
repository.Account = previousMasterAccount with { Permissions = [.. previousMasterAccount.Permissions, "MATERIALES.CONSULTAR"] };
var beforeMaterialLookup=repository.Account;
repository.Account=repository.Account with {Permissions=[..repository.Account.Permissions,"MATERIALES.CREAR","REPORTES.IMPRIMIR","TARIFARIOS.CONSULTAR","UNIDADES.CONSULTAR"]};
var withholdingForm=await maintenanceClient.GetStringAsync("/Maestros/materiales/Nuevo");
Check(withholdingForm.Contains("material-withholding-lookup")&&withholdingForm.Contains("Buscar detracción")&&
    !withholdingForm.Contains("<select id=\"field-CodigoDetraccion\""),"Materiales reutiliza el diálogo de detracciones de comprobantes");
var filteredMaterials=await maintenanceClient.GetStringAsync("/Maestros/materiales?active=false&affectedByWithholding=true&search=prueba-reporte");
Check(maintenanceFactory.Maintenance.LastActive==false&&maintenanceFactory.Maintenance.LastAffected==true&&
    filteredMaterials.Contains("name=\"active\"")&&filteredMaterials.Contains("affectedByWithholding=true"),
    "Materiales envía los filtros de estado y detracción y los conserva en los enlaces");
var filteredMaterialPrint=await maintenanceClient.GetStringAsync("/Maestros/materiales?active=false&affectedByWithholding=true&search=prueba-reporte&print=true");
var materialPositionList = WebUtility.HtmlDecode(filteredMaterials);
Check(materialPositionList.Contains("Posición") && materialPositionList.Contains("1,148") &&
    WebUtility.HtmlDecode(filteredMaterialPrint).Contains("Posición") && filteredMaterialPrint.Contains("1,148"),
    "Materiales muestra la posicion con miles en el listado y en la impresion");
var auditColumns = new[] { "Registro", "Registrado por", "Actualización", "Actualizado por" };
var materialReportHtml = WebUtility.HtmlDecode(filteredMaterialPrint);
Check(materialReportHtml.Contains(">Unidad</th>") && !materialReportHtml.Contains(">Código SUNAT</th>"),
    "La impresión de materiales muestra la unidad y omite el código SUNAT incluso con permiso de unidades");
Check(auditColumns.All(column => !materialPositionList.Contains($">{column}</th>") &&
    materialReportHtml.Contains($">{column}</th>")) &&
    materialPositionList.Contains(">Tarifa USD</th>") && materialPositionList.Contains(">25.00</td>") &&
    materialReportHtml.Contains(">Tarifa USD</th>"),
    "Materiales muestra la tarifa USD y reserva las columnas de auditoria para la impresion");
Check(materialPositionList.Contains(">Unidad</th>") && materialPositionList.Contains(">Metro lineal</td>"),
    "El listado de materiales muestra la unidad de medida");
Check(maintenanceFactory.Maintenance.LastActive==false&&maintenanceFactory.Maintenance.LastAffected==true&&
    WebUtility.HtmlDecode(filteredMaterialPrint).Contains("Afecto a detracción")&&filteredMaterialPrint.Contains("Inactivo"),
    "La impresión aplica los filtros e incluye el estado y la afectación a detracción");
repository.Account=beforeMaterialLookup;
var materialTariffHtml = await maintenanceClient.GetStringAsync("/Maestros/materiales/1");
repository.Account = previousMasterAccount;
Check(Regex.IsMatch(materialTariffHtml,
    """<a(?=[^>]*data-material-price-open)(?=[^>]*data-hyt-record-action="consult")(?=[^>]*href="[^"]+/Editar")[^>]*>Consultar</a>""") &&
    !Regex.IsMatch(materialTariffHtml, """<a[^>]*data-material-price-open[^>]*>(Ver|Editar)</a>"""),
    "Consultar el tarifario del material conserva el pop-up y abre en edición si corresponde");
var clientForm = await maintenanceClient.GetStringAsync("/Maestros/clientes/Nuevo");
Check(clientForm.Contains("internal-record-code") && clientForm.Contains("__RequestVerificationToken") && clientForm.Contains("master-lookup"), "Ficha nueva MVC contiene campos, antifalsificación y popup");
var invalidMaster = await maintenanceClient.PostAsync("/Maestros/clientes/Guardar", new FormUrlEncodedContent(new Dictionary<string, string> { ["__RequestVerificationToken"] = await MaintenanceToken("/Maestros/clientes/Nuevo") }));
Check(invalidMaster.StatusCode == HttpStatusCode.OK && maintenanceFactory.Maintenance.SaveCount == 0 &&
    !(await invalidMaster.Content.ReadAsStringAsync()).Contains("hyt-success-notice"),
    "Formulario inválido conserva la vista sin mostrar una confirmación de guardado");
var savedMaster = await maintenanceClient.PostAsync("/Maestros/clientes/Guardar", new FormUrlEncodedContent(new Dictionary<string, string>
{ ["__RequestVerificationToken"] = await MaintenanceToken("/Maestros/clientes/Nuevo"), ["Fields[Codigo]"] = "0002-X", ["Fields[TipoEntidad]"] = "JURIDICA", ["Fields[RazonSocial]"] = "Cliente", ["Fields[TipoIdentificacion]"] = "RUC", ["Fields[NumeroIdentificacion]"] = "20123456789", ["Fields[Activo]"] = "true", ["ReturnUrl"] = "https://externo.example" }));
Check(savedMaster.StatusCode == HttpStatusCode.Redirect && maintenanceFactory.Maintenance.SaveCount == 1 && !savedMaster.Headers.Location!.OriginalString.Contains("externo.example"), "Guardado MVC usa repositorio y rechaza retorno externo");
var savedMasterHtml = await maintenanceClient.GetStringAsync(savedMaster.Headers.Location!);
Check(savedMasterHtml.Contains("""<p class="hyt-success-notice" role="status">Registro guardado.</p>"""),
    "Guardar un maestro muestra la confirmación verde al volver a la ficha");
Check(!(await maintenanceClient.GetStringAsync(savedMaster.Headers.Location!)).Contains("hyt-success-notice"),
    "La confirmación verde aparece una sola vez después de guardar");
Check((await maintenanceClient.GetAsync("/Maestros/clientes/999")).StatusCode == HttpStatusCode.NotFound, "Ficha inexistente responde 404");
Check((await maintenanceClient.GetAsync("/Maestros/clientes/Ayuda?page=0")).StatusCode == HttpStatusCode.BadRequest, "Ayuda rechaza página inválida");
var lookupJson = await maintenanceClient.GetStringAsync("/Maestros/clientes/Ayuda?page=2&search=tienda");
Check(lookupJson.Contains("0001-A") && maintenanceFactory.Maintenance.LastPage == 2, "Ayuda consulta resultados paginados del repositorio");
var published = await maintenanceClient.GetStringAsync("/Maestros/versiones-tarifario/2/Editar");
Check(!published.Contains("Guardar registro"), "Versión publicada abre ficha inmutable");
Check((await maintenanceClient.PostAsync("/Maestros/versiones-tarifario/Guardar", new FormUrlEncodedContent(new Dictionary<string, string> { ["Id"] = "2", ["__RequestVerificationToken"] = await MaintenanceToken("/Maestros/versiones-tarifario/2") }))).StatusCode == HttpStatusCode.BadRequest, "POST directo no modifica versión publicada");
var versionToken = await MaintenanceToken("/Maestros/versiones-tarifario/1");
Check((await maintenanceClient.PostAsync("/Maestros/versiones-tarifario/1/Publicar", new FormUrlEncodedContent(new Dictionary<string,string> { ["__RequestVerificationToken"] = versionToken, ["rowVersion"] = Convert.ToBase64String(new byte[8]) }))).StatusCode == HttpStatusCode.BadRequest && maintenanceFactory.Maintenance.Publications == 0, "Publicación exige confirmación explícita");
var publishResponse = await maintenanceClient.PostAsync("/Maestros/versiones-tarifario/1/Publicar", new FormUrlEncodedContent(new Dictionary<string,string> { ["__RequestVerificationToken"] = versionToken, ["rowVersion"] = Convert.ToBase64String(new byte[8]), ["confirmed"] = "true" }));
Check(publishResponse.StatusCode == HttpStatusCode.Redirect && maintenanceFactory.Maintenance.Publications == 1, "Publicación confirmada pasa versión original al repositorio");
var copyResponse = await maintenanceClient.PostAsync("/Maestros/versiones-tarifario/2/Copiar", new FormUrlEncodedContent(new Dictionary<string,string> { ["__RequestVerificationToken"] = versionToken, ["rowVersion"] = Convert.ToBase64String(new byte[8]), ["confirmed"] = "true" }));
Check(copyResponse.StatusCode == HttpStatusCode.Redirect && copyResponse.Headers.Location!.OriginalString.StartsWith("/Maestros/versiones-tarifario/3") && maintenanceFactory.Maintenance.Copies == 1, "Copia abre la nueva versión devuelta por el repositorio");
var getPublication = await maintenanceClient.GetAsync("/Maestros/versiones-tarifario/1/Publicar");
Check(getPublication.StatusCode is HttpStatusCode.MethodNotAllowed or HttpStatusCode.NotFound && maintenanceFactory.Maintenance.Publications == 1, "Publicación no se ejecuta por GET");
repository.Account = repository.Account with { Permissions = ["CONFIGURACION.CONSULTAR", "CONFIGURACION.EDITAR", "TARIFARIOS.CONSULTAR", "CLIENTES.CONSULTAR"] };
var rateHtml = await maintenanceClient.GetStringAsync("/Configuracion/TasasIGV");
Check(rateHtml.Contains("0.18") && rateHtml.Contains("20 por página") && rateHtml.Contains("ExpectedLatest"), "Listado de vigencias muestra tasa, paginación y versión de configuración");
var invalidRate = await maintenanceClient.PostAsync("/Configuracion/TasasIGV/Agregar", new FormUrlEncodedContent(new Dictionary<string,string> { ["__RequestVerificationToken"] = await MaintenanceToken("/Configuracion/TasasIGV"), ["From"] = "2027-01-01", ["Value"] = "18", ["Reason"] = "Cambio" }));
Check(invalidRate.StatusCode == HttpStatusCode.OK && maintenanceFactory.TaxRates.Added == 0, "Tasa 18 se rechaza; se requiere fracción como 0.18");
var staleRate = await maintenanceClient.PostAsync("/Configuracion/TasasIGV/Agregar", new FormUrlEncodedContent(new Dictionary<string,string> { ["__RequestVerificationToken"] = await MaintenanceToken("/Configuracion/TasasIGV"), ["From"] = "2027-01-01", ["Value"] = "0.19", ["Reason"] = "Cambio", ["ExpectedLatest"] = "2025-01-01" }));
Check(staleRate.StatusCode == HttpStatusCode.OK && maintenanceFactory.TaxRates.Added == 0 && (await staleRate.Content.ReadAsStringAsync()).Contains("vigencias cambiaron"), "Vigencia concurrente se informa sin sobrescribir cambios");
var validRate = await maintenanceClient.PostAsync("/Configuracion/TasasIGV/Agregar", new FormUrlEncodedContent(new Dictionary<string,string> { ["__RequestVerificationToken"] = await MaintenanceToken("/Configuracion/TasasIGV"), ["From"] = "2027-01-01", ["Value"] = "0.19", ["Reason"] = "Cambio", ["ExpectedLatest"] = "2026-01-01" }));
Check(validRate.StatusCode == HttpStatusCode.Redirect && maintenanceFactory.TaxRates.Added == 1, "Nueva vigencia válida utiliza el repositorio");
Check((await maintenanceClient.GetStringAsync("/Maestros/versiones-tarifario/1/Predeterminados")).Contains("CodigoMonedaPredeterminada"), "Ayuda de predeterminados devuelve datos permitidos de la versión");
Check((await maintenanceClient.GetAsync("/Maestros/versiones-tarifario/2/Predeterminados")).StatusCode == HttpStatusCode.BadRequest, "Versión publicada no sirve de padre editable para partidas nuevas");
maintenanceFactory.Maintenance.Unavailable = true;
var unavailable = await maintenanceClient.GetAsync("/Maestros/clientes/1");
Check(unavailable.StatusCode == HttpStatusCode.ServiceUnavailable && !(await unavailable.Content.ReadAsStringAsync()).Contains("Datos internos de prueba"), "Fallo de datos devuelve 503 sin detalles internos");
maintenanceFactory.Maintenance.Unavailable = false;
repository.Account = repository.Account with { Permissions = MaintenanceDefinitions.All.SelectMany(entity => new[] { entity.Permission + ".CONSULTAR", entity.Permission + ".EDITAR" }).Distinct().ToArray() };
foreach (var definition in MaintenanceDefinitions.All.Where(item=>item.Key is not ("proveedor-cliente" or "tarifarios")))
{
    Check((await maintenanceClient.GetAsync($"/Maestros/{definition.Key}/Nuevo")).StatusCode == HttpStatusCode.OK && (await maintenanceClient.GetAsync($"/Maestros/{definition.Key}")).StatusCode == HttpStatusCode.OK, "Listado y ficha disponibles: " + definition.Title);
}
maintenanceFactory.Maintenance.ConcurrentSave = true;
var concurrentResponse = await maintenanceClient.PostAsync("/Maestros/clientes/Guardar", new FormUrlEncodedContent(new Dictionary<string,string>
{ ["__RequestVerificationToken"] = await MaintenanceToken("/Maestros/clientes/1/Editar"), ["Id"] = "1", ["RowVersion"] = Convert.ToBase64String(new byte[8]), ["Fields[Codigo]"] = "C1", ["Fields[TipoEntidad]"] = "JURIDICA", ["Fields[RazonSocial]"] = "Edición conservada", ["Fields[TipoIdentificacion]"] = "RUC", ["Fields[NumeroIdentificacion]"] = "20123456789", ["Fields[Activo]"] = "true" }));
var concurrentHtml = WebUtility.HtmlDecode(await concurrentResponse.Content.ReadAsStringAsync());
Check(concurrentResponse.StatusCode == HttpStatusCode.OK && concurrentHtml.Contains("registro cambió") && concurrentHtml.Contains("Edición conservada") && maintenanceFactory.Maintenance.SaveCount == 1, "Conflicto de edición conserva datos introducidos y no sobrescribe el registro");
maintenanceFactory.Maintenance.ConcurrentSave = false;
repository.Account = repository.Account with { Permissions = ["PRESUPUESTOS.CONSULTAR","PRESUPUESTOS.EDITAR"] };
var budgetListHtml=await maintenanceClient.GetStringAsync("/Presupuestos?search=cliente&from=2026-10-03&to=2026-11-03&page=2");
Check(budgetListHtml.Contains("<td>S/ 100.00</td>") && budgetListHtml.Contains("FICO-001 Tienda Centro") && !budgetListHtml.Contains(">Moneda</th>"),"Presupuestos muestra el FICO junto a la tienda y el símbolo junto al importe");
Check(budgetListHtml.Contains("PPTO-1")&&!budgetListHtml.Contains("Cliente <prueba>")&&maintenanceFactory.Budgets.RequestedPage==2&&maintenanceFactory.Budgets.From==new DateTimeOffset(2026,10,3,5,0,0,TimeSpan.Zero)&&maintenanceFactory.Budgets.Until==new DateTimeOffset(2026,11,4,5,0,0,TimeSpan.Zero),"Presupuestos filtra límites UTC de Perú y codifica la grilla");
var budgetConsult = ConsultLink(budgetListHtml);
var consultedBudget = await maintenanceClient.GetStringAsync(budgetConsult);
var budgetHeading = Regex.Match(consultedBudget, @"<header class=""hyt-page-header hyt-budget-header""[\s\S]*?</header>").Value;
Check(budgetConsult.StartsWith("/Presupuestos/1?", StringComparison.Ordinal) &&
    Regex.Matches(budgetListHtml, ">Consultar</a>").Count == 1 &&
    !Regex.IsMatch(budgetListHtml, ">(Ver|Editar)</a>") && budgetListHtml.Contains("Marcar como Enviada") &&
    budgetHeading.Contains("Editar presupuesto") && consultedBudget.Contains("data-read-only=\"true\"") &&
    !consultedBudget.Contains("Guardar presupuesto"),
    "Consultar abre en lectura aunque el usuario pueda editar y conserva las acciones del listado");
var editBudgetLink = WebUtility.HtmlDecode(Regex.Match(budgetHeading, """href="([^"]+)"[^>]*>Editar presupuesto</a>""").Groups[1].Value);
var editFromConsult = await maintenanceClient.GetStringAsync(editBudgetLink);
var returnToBudget = WebUtility.HtmlDecode(Regex.Match(editFromConsult, """href="([^"]+)"[^>]*>Volver a la consulta</a>""").Groups[1].Value);
Check(editFromConsult.Contains("Guardar presupuesto") && returnToBudget.StartsWith("/Presupuestos/1?", StringComparison.Ordinal) &&
    returnToBudget.Contains("revisionId=1") && returnToBudget.Contains("page%3D2") && returnToBudget.Contains("search%3Dcliente") &&
    (await maintenanceClient.GetStringAsync(returnToBudget)).Contains("data-read-only=\"true\"") && maintenanceFactory.Budgets.Saved == 0,
    "Volver a la consulta desde edición conserva la revisión y los filtros del listado sin guardar");
var approvedBudget = await maintenanceClient.GetStringAsync("/Presupuestos?search=prueba-reporte&page=2");
Check(ConsultLink(approvedBudget).StartsWith("/Presupuestos/21?", StringComparison.Ordinal),
    "Consultar abre en lectura un presupuesto aprobado incluso con permiso de edición");
var newBudgetHtml=await maintenanceClient.GetStringAsync("/Presupuestos/Nuevo");
Check(newBudgetHtml.Contains("Guardar presupuesto") && !newBudgetHtml.Contains("Volver a la consulta"),
    "Nuevo abre directamente el formulario de registro");
Check(newBudgetHtml.Contains("Draft.Revision[ContratoMarco]")&&!newBudgetHtml.Contains("Draft.Revision[NumeroCotizacionCliente]")&&!newBudgetHtml.Contains("data-replace-tariff")&&newBudgetHtml.Contains("budget-line-template")&&newBudgetHtml.Contains("budget-lookup"),"Ficha conserva las ayudas y asigna automáticamente cotización y tarifa");
Check(Regex.IsMatch(newBudgetHtml, @"<input id=""budget-Firmante""[^>]*value=""Firmante de prueba""") &&
    Regex.IsMatch(newBudgetHtml, @"<input id=""budget-CargoFirmante""[^>]*value=""Comercial""") &&
    newBudgetHtml.IndexOf("id=\"budget-Consideraciones\"", StringComparison.Ordinal) <
        newBudgetHtml.IndexOf("id=\"budget-Firmante\"", StringComparison.Ordinal),
    "El presupuesto nuevo precarga los campos de firma debajo de Consideraciones");
Check(newBudgetHtml.Contains("Draft.Revision[TipoFormato]") && newBudgetHtml.Contains("data-line-unit-choice") &&
    newBudgetHtml.Contains("value=\"UND\" data-unit-label=\"UND - Unidad\">UND - Unidad</option>"), "La lista muestra la abreviatura y el nombre de la unidad");
var budgetToken=await MaintenanceToken("/Presupuestos/Nuevo");
var invalidBudget=await maintenanceClient.PostAsync("/Presupuestos/Guardar",new FormUrlEncodedContent(new Dictionary<string,string>{["__RequestVerificationToken"]=budgetToken}));
Check(invalidBudget.StatusCode==HttpStatusCode.OK&&maintenanceFactory.Budgets.Saved==0,"Presupuesto inválido conserva formulario y no guarda");
var draftBudgetFields=new Dictionary<string,string>{["__RequestVerificationToken"]=budgetToken,["Draft.ClienteId"]="1",["Draft.TiendaId"]="1",["Draft.DetalleNeto"]="true",["Draft.TipoAtencion"]="EMERGENCIA",["Draft.Revision[FechaEjecucion]"]="2026-11-03",["Draft.Descripcion"]="Servicio",["Draft.Revision[FechaEmision]"]="2026-11-03",["Draft.Revision[CodigoMoneda]"]="PEN",["Draft.Revision[CodigoTipoIGV]"]="SIN_IGV",["ReturnUrl"]="https://externo.example"};
draftBudgetFields["Draft.Revision[Firmante]"] = "Firma personalizada";
draftBudgetFields["Draft.Revision[CargoFirmante]"] = "Jefatura de operaciones";
var savedBudget=await maintenanceClient.PostAsync("/Presupuestos/Guardar",new FormUrlEncodedContent(draftBudgetFields));
Check(maintenanceFactory.Budgets.LastPayload!.Contains("\"Firmante\":\"Firma personalizada\"") &&
    maintenanceFactory.Budgets.LastPayload.Contains("\"CargoFirmante\":\"Jefatura de operaciones\""),
    "Guardar envia el nombre y cargo modificados con la revision");
Check(savedBudget.StatusCode==HttpStatusCode.Redirect&&maintenanceFactory.Budgets.Saved==1&&!savedBudget.Headers.Location!.OriginalString.Contains("externo.example")&&maintenanceFactory.Budgets.LastPayload!.Contains("EMERGENCIA")&&maintenanceFactory.Budgets.LastPayload.Contains("\"RevalorizarMoneda\":true"),"Borrador de emergencia se guarda por repositorio y rechaza retorno externo");
var readBudget=await maintenanceClient.GetStringAsync("/Presupuestos/1");
Check(readBudget.Contains("<fieldset disabled")&&!readBudget.Contains("Guardar borrador")&&readBudget.Contains("budget-record-number"),"Consulta de presupuesto no permite editar campos");
Check((await maintenanceClient.GetAsync("/Presupuestos/999")).StatusCode==HttpStatusCode.NotFound,"Presupuesto inexistente responde 404");
Check((await maintenanceClient.GetAsync("/Presupuestos/2/Editar")).StatusCode==HttpStatusCode.BadRequest,"No se abre edición de una revisión enviada");
Check(WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Presupuestos/2/NuevaRevision?revisionId=2")).Contains("Nueva revisión a partir"),"Corrección de revisión enviada abre nueva revisión");
var tariffBudgetJson=await maintenanceClient.GetStringAsync("/Presupuestos/Tarifario?clientId=1&date=2026-11-03&currency=USD&page=2");
Check(tariffBudgetJson.Contains("0001-A")&&tariffBudgetJson.Contains("\"price\":null")&&tariffBudgetJson.Contains("Sur, Centro"),"Ayuda de presupuesto muestra zonas informativas y USD pendiente");
var previewFields=new Dictionary<string,string>(draftBudgetFields){["Draft.Partidas[0].Cantidad"]="2.00",["Draft.Partidas[0].PrecioManual"]="10.00",["Draft.Partidas[0].CodigoMonedaOrigen"]="PEN",["Draft.Partidas[0].CodigoTipoIGVOrigen"]="SIN_IGV"};
var previewBudget=await maintenanceClient.PostAsync("/Presupuestos/Calcular",new FormUrlEncodedContent(previewFields));
var previewData=System.Text.Json.JsonDocument.Parse(await previewBudget.Content.ReadAsStringAsync());
Check(previewBudget.StatusCode==HttpStatusCode.OK&&previewData.RootElement.GetProperty("totals").GetProperty("total").GetDecimal()==23.60m,"Previsualización calcula en servidor con dos decimales");
var manualStateFields=new Dictionary<string,string>
{
    ["__RequestVerificationToken"]=budgetToken,["Id"]="1",["RevisionId"]="1",
    ["HeaderVersion"]=Convert.ToBase64String(new byte[8]),["RevisionVersion"]=Convert.ToBase64String(new byte[8]),
    ["NewState"]="ENVIADO",["EventDate"]="2026-11-03",["SendTime"]="14:35",["Reason"]="Envío por correo"
};
var stateBudget=await maintenanceClient.PostAsync("/Presupuestos/Estado",new FormUrlEncodedContent(manualStateFields));
Check(stateBudget.StatusCode==HttpStatusCode.Redirect&&maintenanceFactory.Budgets.StateChanges==1&&
    maintenanceFactory.Budgets.LastStateDate==new DateOnly(2026,11,3)&&maintenanceFactory.Budgets.LastSentTime==new TimeOnly(14,35)&&!string.IsNullOrWhiteSpace(maintenanceFactory.Budgets.LastResponsible),
    "Enviada guarda fecha indicada, observación y responsable de sesión");
var budgetEditor=await maintenanceClient.GetStringAsync("/Presupuestos/1/Editar");
Check(new[]{readBudget,budgetEditor}.All(html=>!html.Contains("Revisiones del presupuesto")&&!html.Contains("Registrar cambio de estado")&&!html.Contains("Crear nueva revisión")),"Consulta y edición sin apartados de revisiones ni cambio de estado");
var statesList=await maintenanceClient.GetStringAsync("/Presupuestos");
Check(new[]{"Registrado","Enviada","Aceptada","Lista para Facturar","Facturada","No Ganada"}.All(statesList.Contains)&&
    statesList.Contains("popovertarget=\"budget-status-legend\"")&&statesList.Contains("Marcar como Enviada")&&
    !statesList.Contains("Rechazada")&&!statesList.Contains(">Observado<"),"Listado usa seis estados comerciales y muestra su leyenda en Estado");
var statePopup=await maintenanceClient.GetStringAsync("/Presupuestos/2/Estado");
Check(statePopup.Contains("value=\"CANCELADO\"")&&statePopup.Contains("No Ganada")&&statePopup.Contains("EventDate")&&
    statePopup.Contains("name=\"Reason\"")&&statePopup.Contains("__RequestVerificationToken")&&!statePopup.Contains("value=\"APROBADO\""),
    "Desde Enviada el formulario de No Ganada ofrece fecha y observación");
foreach (var popup in new[] { await maintenanceClient.GetStringAsync("/Presupuestos/1/Estado"), statePopup })
{
    var observation = Regex.Match(popup, """<textarea[^>]*name="Reason"[^>]*>""").Value;
    Check(observation.Contains("maxlength=\"2000\"") && !observation.Contains("required"),
        "La observación del cambio de estado figura como opcional y conserva su límite");
}
maintenanceFactory.Budgets.ListState="ENVIADO";
Check((await maintenanceClient.GetStringAsync("/Presupuestos")).Contains("Marcar como No Ganada"),
    "Un presupuesto enviado sin guía ofrece marcar No Ganada");
maintenanceFactory.Budgets.RegisteredGuide=true;
Check(!(await maintenanceClient.GetStringAsync("/Presupuestos")).Contains("Marcar como No Ganada") &&
    (await maintenanceClient.GetAsync("/Presupuestos/2/Estado")).StatusCode==HttpStatusCode.Conflict,
    "Un presupuesto con guía oculta la acción No Ganada y rechaza abrir su formulario");
maintenanceFactory.Budgets.RegisteredGuide=false;
maintenanceFactory.Budgets.ListState="BORRADOR";
Check((await maintenanceClient.GetAsync("/Presupuestos/88/Editar")).StatusCode==HttpStatusCode.OK,"Revisión histórica observada admite edición directa");
foreach(var target in new[]{"ENVIADO","CANCELADO"})
{
    manualStateFields["NewState"]=target;
    foreach(var requiredField in target=="ENVIADO" ? new[]{"EventDate","SendTime"} : new[]{"EventDate"})
    {
        var incomplete=manualStateFields.Where(entry=>entry.Key!=requiredField);
        Check((await maintenanceClient.PostAsync("/Presupuestos/Estado",new FormUrlEncodedContent(incomplete))).StatusCode==HttpStatusCode.BadRequest,
            target+" exige "+requiredField);
    }
    var withoutObservation = manualStateFields.Where(entry => entry.Key != "Reason");
    Check((await maintenanceClient.PostAsync("/Presupuestos/Estado",new FormUrlEncodedContent(withoutObservation))).StatusCode==HttpStatusCode.Redirect &&
        maintenanceFactory.Budgets.StateChanges == (target == "ENVIADO" ? 2 : 3), target+" se registra sin observación");
    var tooLong = new Dictionary<string,string>(manualStateFields) { ["Reason"] = new string('a', 2001) };
    Check((await maintenanceClient.PostAsync("/Presupuestos/Estado",new FormUrlEncodedContent(tooLong))).StatusCode==HttpStatusCode.BadRequest,
        target+" rechaza observación de más de 2000 caracteres");
}
manualStateFields["NewState"]="APROBADO";
Check((await maintenanceClient.PostAsync("/Presupuestos/Estado",new FormUrlEncodedContent(manualStateFields))).StatusCode==HttpStatusCode.BadRequest,
    "Aceptada no se asigna manualmente");
repository.Account = repository.Account with { Permissions = ["PRESUPUESTOS.CONSULTAR"] };
var readOnlyBudgetLink = ConsultLink(await maintenanceClient.GetStringAsync("/Presupuestos"));
Check(readOnlyBudgetLink.StartsWith("/Presupuestos/1?", StringComparison.Ordinal) &&
    !(await maintenanceClient.GetStringAsync(readOnlyBudgetLink)).Contains("Guardar presupuesto"),
    "Consultar abre en lectura cuando el usuario no puede editar presupuestos");
Check((await maintenanceClient.GetAsync("/Presupuestos/Nuevo")).StatusCode==HttpStatusCode.Redirect,"Consulta de presupuestos no concede permiso de crear");
repository.Account=repository.Account with {Permissions=["CONFIGURACION.CONSULTAR","CONFIGURACION.EDITAR","PRESUPUESTOS.CONSULTAR","REPORTES.CONSULTAR"]};
var companyHtml=await maintenanceClient.GetStringAsync("/Configuracion/HYT");
Check(companyHtml.Contains("Fields[Ruc]")&&WebUtility.HtmlDecode(companyHtml).Contains("03/11/2026 13:30"),"Configuración corporativa muestra campos y fechas de Perú");
var badCompany=await maintenanceClient.PostAsync("/Configuracion/HYT/Guardar",new FormUrlEncodedContent(new Dictionary<string,string>{["__RequestVerificationToken"]=await MaintenanceToken("/Configuracion/HYT"),["Fields[Ruc]"]="123",["Fields[RazonSocial]"]="HYT"}));
Check(badCompany.StatusCode==HttpStatusCode.OK&&maintenanceFactory.Company.Saves==0,"Configuración exige RUC de once dígitos");
var goodCompany=await maintenanceClient.PostAsync("/Configuracion/HYT/Guardar",new FormUrlEncodedContent(new Dictionary<string,string>{["__RequestVerificationToken"]=await MaintenanceToken("/Configuracion/HYT"),["Id"]="1",["RowVersion"]=Convert.ToBase64String(new byte[8]),["Fields[Ruc]"]="00000000000",["Fields[RazonSocial]"]="HYT PRUEBA"}));
Check(goodCompany.StatusCode==HttpStatusCode.Redirect&&maintenanceFactory.Company.Saves==1,"Configuración guarda por repositorio con versión original");
Check(companyHtml.Contains("Subir firma para presupuesto")&&companyHtml.Contains("multipart/form-data"),"Configuración permite subir firma JPG/PNG");
var signatureBytes=Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9Wl6mGsAAAAASUVORK5CYII=");
async Task<HttpResponseMessage> UploadSignatureForTest(byte[] bytes,string filename)
{
    var token=await MaintenanceToken("/Configuracion/HYT");
    using var body=new MultipartFormDataContent();body.Add(new StringContent("Firma de prueba"),"signatureName");body.Add(new StringContent(token),"__RequestVerificationToken");body.Add(new StringContent(Convert.ToBase64String(new byte[8])),"rowVersion");body.Add(new ByteArrayContent(bytes),"signature",filename);
    return await maintenanceClient.PostAsync("/Configuracion/HYT/Firma",body);
}
await UploadSignatureForTest("<svg/>"u8.ToArray(),"firma.svg");
Check(maintenanceFactory.Company.SignatureJson is null,"Firma rechaza SVG y conserva configuración previa");
await UploadSignatureForTest(signatureBytes,"firma.png");
Check(maintenanceFactory.Company.SignatureJson is not null,"Firma PNG válida guarda metadatos privados por repositorio");
var signatureResponse=await maintenanceClient.GetAsync("/Configuracion/HYT/Firma");
Check(signatureResponse.StatusCode==HttpStatusCode.OK&&signatureResponse.Content.Headers.ContentType?.MediaType=="image/png"&&(await signatureResponse.Content.ReadAsByteArrayAsync()).SequenceEqual(signatureBytes),"Vista autorizada recupera firma con integridad");
Check(companyHtml.Contains("Fields[SubtituloCotizacion]"),"Configuración ofrece subtítulo de cotización editable");
repository.Account=repository.Account with {Permissions=repository.Account.Permissions.Concat(new[]{"PRESUPUESTOS.EDITAR"}).ToArray()};
var printHeadingView=await maintenanceClient.GetStringAsync("/Presupuestos/1");
var printHeadingEdit=await maintenanceClient.GetStringAsync("/Presupuestos/1/Editar");
foreach(var savedView in new[]{printHeadingView,printHeadingEdit})
{
    var heading=Regex.Match(savedView,@"<header class=""hyt-page-header hyt-budget-header""[\s\S]*?</header>").Value;
    Check(heading.Contains("hyt-budget-print-card")&&heading.Contains("value=\"NUEVO\"")&&heading.Contains("value=\"ANTERIOR\"")&&heading.Contains("__RequestVerificationToken")&&!savedView.Contains("Consultar impresiones conservadas"),"Consulta y edición guardadas muestran ambos formatos dentro del título sin enlace histórico");
}
Check(!(await maintenanceClient.GetStringAsync("/Presupuestos/Nuevo")).Contains("hyt-budget-print-card"),"Presupuesto sin guardar no muestra opciones de impresión");
const string changePath = "/Presupuestos/1/Corregir/CAMBIAR_TIPO";
const string deletePath = "/Presupuestos/1/Corregir/ELIMINAR";
using var deniedCorrection = await maintenanceClient.GetAsync(changePath);
Check(!printHeadingView.Contains("/Corregir/") && (deniedCorrection.StatusCode == HttpStatusCode.Forbidden ||
    deniedCorrection.Headers.Location?.OriginalString.Contains("/Denegado", StringComparison.Ordinal) == true),
    "Editar no concede acceso a las correcciones de presupuesto");
var unprivileged = repository.Account;
repository.Account = unprivileged with { Permissions = unprivileged.Permissions.Concat(["PRESUPUESTOS.CAMBIAR_TIPO"]).ToArray() };
var changeOnly = await maintenanceClient.GetStringAsync("/Presupuestos/1");
Check(changeOnly.Contains(changePath) && !changeOnly.Contains(deletePath), "El permiso de cambio no permite eliminar");
repository.Account = unprivileged with { Permissions = unprivileged.Permissions.Concat(["PRESUPUESTOS.CAMBIAR_TIPO","PRESUPUESTOS.ELIMINAR"]).ToArray() };
var correctable = await maintenanceClient.GetStringAsync("/Presupuestos/1");
var correctionHeading = Regex.Match(correctable, @"<header class=""hyt-page-header hyt-budget-header""[\s\S]*?</header>").Value;
Check(correctionHeading.Contains(changePath) && correctionHeading.Contains(deletePath) && correctionHeading.Contains("Editar presupuesto"),
    "Consulta de registrado muestra las acciones al lado de Editar en el encabezado");
foreach (var url in new[] { "/Presupuestos", "/Presupuestos/1/Editar", "/Presupuestos/Nuevo", "/Presupuestos/2", "/Presupuestos/55" })
    Check(!(await maintenanceClient.GetStringAsync(url)).Contains("/Corregir/"), "Sin acciones de corrección en " + url);
var changeModal = WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync(changePath));
var deleteModal = WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync(deletePath));
var olderModal = WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Presupuestos/52/Corregir/CAMBIAR_TIPO"));
Check(changeModal.Contains("PS 000002") && changeModal.Contains("quedará disponible") && changeModal.Contains("ExecutionDate")
    && changeModal.Contains("100.00") && changeModal.Contains("Motivo del cambio"), "Cambio indica ejecución, correlativo y monto sin IGV");
Check(olderModal.Contains("quedará sin usar") && olderModal.Contains("Se retirará la ejecución") && !olderModal.Contains("ExecutionDate"),
    "Emergencia intermedia informa el hueco y la retirada de ejecución");
Check(deleteModal.Contains("no se puede deshacer") && !deleteModal.Contains("ExecutionDate"), "La eliminación muestra una advertencia explícita");
var correctionFields = new Dictionary<string,string> {
    ["__RequestVerificationToken"]=await MaintenanceToken("/Presupuestos/1"), ["revisionId"]="1",
    ["headerVersion"]=Convert.ToBase64String(new byte[8]), ["revisionVersion"]=Convert.ToBase64String(new byte[8]),
    ["releaseNumber"]="true", ["nextNumber"]="PS 000002", ["reason"]="Error de registro"
};
async Task<HttpStatusCode> PostCorrection(string path) =>
    (await maintenanceClient.PostAsync(path, new FormUrlEncodedContent(correctionFields))).StatusCode;
Check(await PostCorrection(changePath) == HttpStatusCode.BadRequest, "No pasa a emergencia sin fecha");
correctionFields["executionDate"]="2026-12-01";
Check(await PostCorrection(changePath) == HttpStatusCode.OK, "Cambio de tipo confirmado con fecha");
correctionFields.Remove("nextNumber");
correctionFields["reason"]=" ";
Check(await PostCorrection(deletePath) == HttpStatusCode.BadRequest, "Eliminar requiere motivo");
correctionFields["reason"]="Digitación duplicada";
Check(await PostCorrection(deletePath) == HttpStatusCode.OK, "Eliminar devuelve el destino del listado");
maintenanceFactory.Budgets.RegisteredGuide=true;
Check(!(await maintenanceClient.GetStringAsync("/Presupuestos/1")).Contains("/Corregir/")
    && await PostCorrection(deletePath) == HttpStatusCode.Conflict && await PostCorrection(changePath) == HttpStatusCode.Conflict,
    "La guía oculta y bloquea ambas acciones en el servidor");
maintenanceFactory.Budgets.RegisteredGuide=false;
repository.Account = unprivileged;
var printToken=await MaintenanceToken("/Presupuestos/1");
async Task<HttpResponseMessage> DownloadBudgetExcel(int id, byte[] version, bool withToken = true)
{
    using var fields = new FormUrlEncodedContent(new Dictionary<string, string>
    {
        ["budgetId"] = id.ToString(), ["revisionId"] = id.ToString(),
        ["version"] = Convert.ToBase64String(version),
        ["__RequestVerificationToken"] = withToken ? printToken : ""
    });
    return await maintenanceClient.PostAsync("/Presupuestos/Impresiones/Excel", fields);
}

Check(Regex.IsMatch(printHeadingView, @"<form\b(?=[^>]*action=""/Presupuestos/Impresiones/Excel"")(?=[^>]*\bdata-hyt-no-loading\b)[^>]*>"),
    "El formulario Excel no bloquea la descarga siguiente");
using (var untrusted = await DownloadBudgetExcel(1, new byte[8], withToken: false))
    Check(untrusted.StatusCode == HttpStatusCode.BadRequest, "Excel exige proteccion antifalsificacion");
using (var stale = await DownloadBudgetExcel(1, [1, 0, 0, 0, 0, 0, 0, 0]))
    Check(stale.StatusCode == HttpStatusCode.Conflict, "Excel rechaza una version anterior");

foreach (var (id, rows, groups, total) in new[] { (1, 1, 1, "118"), (50, 40, 4, "4720"), (51, 0, 1, ""), (52, 1, 1, "118") })
{
    using var response = await DownloadBudgetExcel(id, new byte[8]);
    Check(response.StatusCode == HttpStatusCode.OK &&
        response.Content.Headers.ContentType?.MediaType == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" &&
        response.Content.Headers.ContentDisposition?.DispositionType == "attachment", "HYT descarga Excel para la revision " + id);
    var series = id == 52 ? "PS" : "PPTO";
    Check(response.Content.Headers.ContentDisposition?.FileNameStar == $"H Y T - PPTO {(id == 52 ? "PS" : "")}{id} - FICO-001 Tienda Centro.xlsx",
        "Excel titula el archivo con serie, correlativo, FICO de la tienda y nombre de tienda");
    var bytes = await response.Content.ReadAsByteArrayAsync();
    using var stream = new MemoryStream(bytes);
    using var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(stream, false);
    var book = doc.WorkbookPart!;
    var worksheet = book.WorksheetParts.Single().Worksheet!;
    var cells = worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().ToDictionary(cell => cell.CellReference!.Value!);
    string CellText(string address) => cells[address].InnerText;
    Check(CellText("B5") == (id == 1 ? "Augusto Angulo 130 - Miraflores." : "Dirección del cliente"),
        "Excel presenta calle y distrito y conserva la dirección sin ubigeo: " + id);
    Check(CellText("A19").StartsWith("Servicio de prueba", StringComparison.Ordinal) &&
        (id != 50 || CellText("A19") == "Servicio de prueba\nGrupo 1"),
        "Excel imprime la descripción del trabajo en la primera fila del detalle: " + id);
    var subtitle = CellText("A2");
    Check(subtitle.Contains("GASFITERÍA, EBANISTERÍA, ELECTRICIDAD") && subtitle.Contains("991346699") &&
        subtitle.Contains("hytserviciosg@gmail.com - rene_torres35@hotmail.com"), "Excel conserva el encabezado comercial de la plantilla");
    var rowOfTotal = 19 + rows + groups + 3;
    Check(CellText($"A{rowOfTotal + 4}") == "Firmante del presupuesto" &&
        CellText($"A{rowOfTotal + 5}") == "Cargo del presupuesto",
        "Excel usa el firmante y cargo guardados en la revision");
    var notes = CellText($"A{rowOfTotal + 2}");
    Check(notes.StartsWith("Consideraciones de prueba.", StringComparison.Ordinal) &&
        cells.Values.Count(cell => cell.InnerText.Contains("Muy atentamente,", StringComparison.Ordinal)) == (id == 50 ? 1 : 0) &&
        (id != 50 || notes.Contains("Sin otro particular quedamos a su disposición.\nMuy atentamente,", StringComparison.Ordinal)),
        "Excel usa las consideraciones guardadas sin despedida fija ni duplicados: " + id);
    Check(CellText("I5") == $"{series} {id}" && CellText("B15") == $"{series} {id}" && CellText("B4") == "Cliente <prueba>" &&
        CellText($"J{rowOfTotal}") == total && !book.ExternalWorkbookParts.Any() &&
        !worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.CellFormula>().Any(), "Excel usa datos guardados y ajusta la zona de totales: " + id);
    if (rows > 0)
        Check(CellText("A20") == "FICO-001 Tienda Centro" && CellText("E20") == "1148" &&
            CellText("F20") == "000SAP" && CellText("J18") == (id == 52 ? "PRECIO (USD)" : "PRECIO (PEN)") &&
            cells["E20"].InlineString is null, "Excel conserva tienda, SAP, posicion numerica y moneda: " + id);
    var styles = book.WorkbookStylesPart!.Stylesheet!;
    uint FormatId(string address) => styles.CellFormats!
        .Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>()
        .ElementAt((int)cells[address].StyleIndex!.Value).NumberFormatId!.Value;
    var currencyFormatId = FormatId($"J{rowOfTotal}");
    var currencyFormat = styles.NumberingFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.NumberingFormat>()
        .Single(format => format.NumberFormatId?.Value == currencyFormatId);
    var symbol = id == 52 ? "$" : "S/";
    Check(currencyFormat.FormatCode == $"\"{symbol} \"#,##0.00" &&
        FormatId($"J{rowOfTotal - 1}") == currencyFormatId && FormatId($"J{rowOfTotal - 2}") == currencyFormatId &&
        (rows == 0 || (FormatId("K19") == currencyFormatId && FormatId("J20") == currencyFormatId &&
            FormatId("K20") == currencyFormatId && FormatId("I20") == 4 && cells["J20"].DataType is null && cells["K20"].DataType is null)),
        "Excel aplica el símbolo a importes numéricos y conserva el formato de cantidad: " + id);
    var output = Environment.GetEnvironmentVariable("HYT_EXCEL_TEST_OUTPUT");
    if (!string.IsNullOrWhiteSpace(output))
        await File.WriteAllBytesAsync(Path.Combine(output, $"Presupuesto-{id}.xlsx"), bytes);
}
foreach(var format in new[]{"NUEVO","ANTERIOR"})
{
    using var document=await maintenanceClient.PostAsync("/Presupuestos/Impresiones/Generar",new FormUrlEncodedContent(new Dictionary<string,string>{["__RequestVerificationToken"]=printToken,["budgetId"]="1",["revisionId"]="1",["version"]=Convert.ToBase64String(new byte[8]),["format"]=format}));
    Check(document.Headers.CacheControl?.NoStore == true, "Impresión sin caché: " + format);
    var html=WebUtility.HtmlDecode(await document.Content.ReadAsStringAsync());
    Check(document.StatusCode==HttpStatusCode.OK&&html.StartsWith("<!DOCTYPE html>",StringComparison.OrdinalIgnoreCase)&&html.Contains("data:image/png;base64,")&&html.Contains(format=="NUEVO"?"118.00":"100.00")&&html.Contains("data-report-print")&&html.Contains("data-report-csv")&&!html.Contains("-empty-row\"><")&&document.Headers.GetValues("Content-Security-Policy").Single().Contains("script-src 'self'"),"Reporte conserva logo e importes y ofrece impresión y CSV: "+format);
    const string expectedTitle = "H Y T - PPTO 1 - FICO-001 Tienda Centro";
    Check(html.Contains($"<title>{expectedTitle}</title>") &&
        Regex.Matches(html, "<td>PPTO 1</td>").Count == 2 && !html.Contains("PPTO 000001"),
        "Impresión muestra el correlativo sin ceros y el título con la tienda: " + format);
    Check(html.Contains("class=\"report-work-description\">Servicio de prueba</span>") &&
        html.Contains(".report-work-description{display:block;text-align:center}"),
        "La fila roja centra la descripción del trabajo: " + format);
    Check(html.Contains("<td>Augusto Angulo 130 - Miraflores.</td>"), "Impresión presenta calle y distrito: " + format);
    Check(html.Contains("Firma autorizada para presupuesto")&&html.Contains(Convert.ToBase64String(signatureBytes)),"Impresión conserva firma embebida desde almacenamiento: "+format);
    Check(html.Contains(GestionServicios.Application.Maintenance.CompanySettings.DefaultSubtitle),"Impresión muestra subtítulo completo desde configuración: "+format);
    Check(format=="NUEVO"?html.Contains("CENTRO SAP FICO")&&html.Contains("<td>FICO-001 Tienda Centro</td><td>F001</td>")&&html.Contains("<td>1,148</td><td>000SAP</td>")&&!html.Contains("<td>0001-A</td>"):html.Contains("P. PARCIAL")&&html.Contains("COSTO FINAL SIN IGV"),"Columnas del formato "+format);
    if(format=="ANTERIOR")Check(html.Contains("<th>TIENDA:</th><td>FICO-001 Tienda Centro</td>"),"Formato anterior muestra FICO y nombre en la cabecera de tienda");
    if(format=="ANTERIOR")Check(html.Contains("COORDINADOR/ENCARGADO:")&&html.Contains("Contacto de tienda"),"Formato anterior muestra contacto de tienda bajo Tienda");
    if(format=="ANTERIOR")Check(!html.Contains("class=\"report-status\"")&&!html.Contains("Coordinador / encargado")&&!html.Contains("Generado ")&&!html.Contains("Los precios unitarios"),"Formato anterior omite estado, responsables internos, generación y notas automáticas");
    Check(!(await document.Content.ReadAsStringAsync()).Contains("Cliente <prueba>"),"Reporte codifica datos de cliente: "+format);
}
foreach (var path in new[] { "/Presupuestos/Impresiones?budgetId=1&revisionId=1", "/Presupuestos/Impresiones/1?download=true" })
    Check((await maintenanceClient.GetAsync(path)).StatusCode == HttpStatusCode.NotFound, "No se publican copias ni historial de impresiones");
var zeroPrint=await maintenanceClient.PostAsync("/Presupuestos/Impresiones/Generar",new FormUrlEncodedContent(new Dictionary<string,string>{["__RequestVerificationToken"]=printToken,["budgetId"]="51",["revisionId"]="51",["version"]=Convert.ToBase64String(new byte[8]),["format"]="NUEVO"}));
Check(zeroPrint.StatusCode==HttpStatusCode.OK&&WebUtility.HtmlDecode(await zeroPrint.Content.ReadAsStringAsync()).Contains("todavía no contiene partidas"),"Borrador sin partidas se identifica en la impresión");
foreach (var (budgetId, format, otherFormat) in new[] { (91, "NUEVO", "ANTERIOR"), (92, "ANTERIOR", "NUEVO") })
{
    var isNew = format == "NUEVO";
    var editView = await maintenanceClient.GetStringAsync($"/Presupuestos/{budgetId}/Editar");
    var need = Regex.Match(editView, @"<input [^>]*data-line-need[^>]*>").Value;
    Check(need.Length > 0 && need.Contains("disabled") == !isNew && need.Contains("readonly") == !isNew,
        "Número de necesidad solo se edita en el formato Nuevo: " + format);
    var view = await maintenanceClient.GetStringAsync($"/Presupuestos/{budgetId}");
    Check(view.Contains($"name=\"format\" value=\"{format}\"") &&
        !view.Contains($"name=\"format\" value=\"{otherFormat}\"") && view.Contains("Exportar a Excel") == isNew,
        "La revisión solo ofrece acciones compatibles con " + format);

    async Task<HttpResponseMessage> GenerateSelectedFormat(string requested) =>
        await maintenanceClient.PostAsync("/Presupuestos/Impresiones/Generar", new FormUrlEncodedContent(new Dictionary<string,string>
        {
            ["__RequestVerificationToken"]=printToken, ["budgetId"]=budgetId.ToString(), ["revisionId"]=budgetId.ToString(),
            ["version"]=Convert.ToBase64String(new byte[8]), ["format"]=requested
        }));

    using var rejected = await GenerateSelectedFormat(otherFormat);
    Check(rejected.StatusCode == HttpStatusCode.BadRequest, "El servidor rechaza otro formato para " + format);
    using var excelByFormat = await DownloadBudgetExcel(budgetId, new byte[8]);
    Check(excelByFormat.StatusCode == (isNew ? HttpStatusCode.OK : HttpStatusCode.BadRequest), "Excel aplica el formato guardado: " + format);
    using var accepted = await GenerateSelectedFormat(format);
    Check(accepted.StatusCode == HttpStatusCode.OK, "Se imprime el formato guardado: " + format);
    var generatedHtml = await accepted.Content.ReadAsStringAsync();
    Check(generatedHtml.Contains("data-report-print") && generatedHtml.Contains("data-report-csv") == isNew,
        "La impresión aplica las acciones del formato guardado: " + format);
}
repository.Account=repository.Account with {Permissions=["PRESUPUESTOS.CONSULTAR"]};
Check((await maintenanceClient.PostAsync("/Presupuestos/Impresiones/Generar", new FormUrlEncodedContent(new Dictionary<string,string>{["__RequestVerificationToken"]=printToken}))).StatusCode==HttpStatusCode.Redirect,"Sin permiso de reportes no se genera la impresión");
Check(!(await maintenanceClient.GetStringAsync("/Presupuestos/1")).Contains("hyt-budget-print-card"),"Sin permiso de reportes no se ofrecen botones de impresión");
repository.Account = repository.Account with { Permissions = ["CLIENTES.CONSULTAR"] };
Check((await maintenanceClient.GetAsync("/Maestros/clientes/Nuevo")).StatusCode == HttpStatusCode.Redirect, "Sin permiso de edición no abre formulario nuevo");


repository.Account=repository.Account with {Permissions=["OC_CLIENTE.CONSULTAR","GUIAS.CONSULTAR","CONFIRMACIONES.CONSULTAR"]};
foreach(var kind in new[]{"oc-cliente","guias","confirmaciones"})
{
    var documentList=await maintenanceClient.GetStringAsync($"/Seguimiento/{kind}?search=OC&page=2&from=2026-11-01&to=2026-11-03");
    Check(documentList.Contains("20 por página")&&documentList.Contains("page=3")&&maintenanceFactory.Documents.Page==2&&maintenanceFactory.Documents.Search=="OC"&&!documentList.Contains("<script>prueba</script>"),"Listado documental filtra, pagina y codifica datos: "+kind);
    var details=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync($"/Seguimiento/{kind}/1"));
    Check(details.Contains("03/11/2026 13:30")&&details.Contains("Fechas y responsables")&&!details.Contains("Historial de acciones")&&details.Contains("Operador"),"Ficha documental muestra responsables y fechas Perú sin historial: "+kind);
}
Check((await maintenanceClient.GetAsync("/Seguimiento/oc-cliente/999")).StatusCode==HttpStatusCode.NotFound,"Documento inexistente responde 404");
Check((await maintenanceClient.GetAsync("/Seguimiento/oc-cliente?page=0")).StatusCode==HttpStatusCode.BadRequest,"Listado documental rechaza página inválida");
const string packetUrl="/Seguimiento/oc-cliente/1/PrepararEnvio";
var packetPermissions=repository.Account.Permissions;
repository.AutoGrantDownload=false;
repository.Account=repository.Account with {Permissions=["OC_CLIENTE.CONSULTAR","GUIAS.CONSULTAR","OC_CLIENTE.DESCARGAR"]};
var blockedPacket=await maintenanceClient.GetAsync(packetUrl);
var blockedUpload=await maintenanceClient.GetAsync("/Seguimiento/oc-cliente?uploadBatch=true");
Check(blockedUpload.StatusCode is HttpStatusCode.Redirect or HttpStatusCode.Forbidden,
    "El marcado de plataforma exige permiso para modificar la OC");
Check(blockedPacket.StatusCode is HttpStatusCode.Redirect or HttpStatusCode.Forbidden,
    "Preparar envío exige los permisos de descarga de OC y Guía");
repository.Account=repository.Account with {Permissions=[..packetPermissions,"OC_CLIENTE.DESCARGAR","GUIAS.DESCARGAR"]};
maintenanceFactory.Documents.PacketFixture=true;
var packetList=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente"));
Check(packetList.Contains("<td>S/ 200.00</td>") && packetList.Contains(">Importe del presupuesto sin IGV</th>") && !packetList.Contains(">Moneda</th>"),"OC identifica el importe sin IGV con su símbolo");
var packet=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync(packetUrl));
var packetAction=Regex.Match(packetList, $"""<a\b[^>]*href="{packetUrl}"[^>]*>Preparar envío para confirmación</a>""").Value;
Check(packetAction.Contains("target=\"_blank\"") && packetAction.Contains("rel=\"noopener\"")
    && !packetAction.Contains("data-document-open")
    && packet.Contains("<!DOCTYPE html>") && packet.Contains("data-packet-zoom-in")
    && packet.Contains("4000509362-POS10-D908") && packet.Contains("D908 RC CEDICAR - POS10")
    && packet.Contains("4000509362_10_D908_H Y T SERVICIOS GENERALES_MC-12-26-N°10977")
    && packet.Contains("Orden.pdf") && packet.Contains("Guía.pdf") && !packet.Contains("Retirado.pdf")
    && packet.Contains("/Seguimiento/guias/Archivos/502?download=True", StringComparison.OrdinalIgnoreCase),
    "La pestaña de preparación incluye los PDF vigentes, el zoom, las marcas y el nombre editable");
maintenanceFactory.Documents.PacketFixture=false;
repository.AutoGrantDownload=true;
repository.Account=repository.Account with {Permissions=packetPermissions};
var menuOc=await maintenanceClient.GetAsync("/modulo/oc-cliente");
Check(menuOc.StatusCode==HttpStatusCode.Redirect&&menuOc.Headers.Location!.ToString().Contains("/Seguimiento/oc-cliente"),"Menú OC abre el listado operativo");
repository.Account=repository.Account with {Permissions=["CLIENTES.CONSULTAR"]};
Check((await maintenanceClient.GetAsync("/Seguimiento/oc-cliente")).StatusCode==HttpStatusCode.Redirect,"Consulta documental exige permiso propio");
repository.Account=repository.Account with {Permissions=["OC_CLIENTE.CONSULTAR","OC_CLIENTE.EDITAR","GUIAS.CONSULTAR","GUIAS.EDITAR","CONFIRMACIONES.CONSULTAR","CONFIRMACIONES.EDITAR","PRESUPUESTOS.CONSULTAR"]};
var uploadPanel=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente?uploadBatch=true&search=oc"));
Check(uploadPanel.Contains("Marcar subida a plataforma") && uploadPanel.Contains("data-platform-id") &&
    uploadPanel.Contains("data-platform-pager") && uploadPanel.Contains("search=oc"), "El diálogo de subida conserva los filtros y la paginación");
const string pendingUploadQuery="state=PENDIENTE_SUBIDA";
var pendingList=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente?"+pendingUploadQuery));
const string pendingStateOption = "<option value=\"PENDIENTE_SUBIDA\" selected=\"selected\">Pendiente de subida a plataforma</option>";
const string orderedPendingOptions = "<option value=\"EJECUTADO\">Ejecutado</option>"+pendingStateOption
    +"<option value=\"CONFIRMADO\">Confirmado</option>";
Check(pendingList.Contains("<td>Ejecutado</td>") && pendingList.Contains("<td>Pendiente de subida</td>")
    && pendingList.Contains(orderedPendingOptions) && pendingList.Contains(pendingUploadQuery)
    && !pendingList.Contains("name=\"pendingUpload\""),
    "La OC conserva Ejecutado y ofrece el filtro de subida entre Ejecutado y Confirmado");
var legacyPendingList=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente?state=EJECUTADO&pendingUpload=true"));
Check(legacyPendingList.Contains(orderedPendingOptions), "El enlace anterior de pendientes selecciona el nuevo filtro");
var pendingBatch=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente?uploadBatch=true&"+pendingUploadQuery));
Check(pendingBatch.Contains(">Pendiente de subida</td>") && pendingBatch.Contains(pendingUploadQuery),
    "El diálogo de subida conserva el estado seleccionado al paginar");
var uploadToken=await MaintenanceToken("/Seguimiento/oc-cliente?uploadBatch=true");
var uploadFields=new Dictionary<string,string>
{
    ["__RequestVerificationToken"]=uploadToken, ["uploadDate"]="2026-12-10", ["returnUrl"]="/Seguimiento/oc-cliente?clientId=1",
    ["selection"]="""[{"Id":"1","Version":"AAAAAAAAAAA="},{"Id":"2","Version":"AAAAAAAAAAA="}]"""
};
using var platformUploadResponse=await maintenanceClient.PostAsync("/Seguimiento/oc-cliente/MarcarSubida",new FormUrlEncodedContent(uploadFields));
Check(platformUploadResponse.StatusCode==HttpStatusCode.OK && maintenanceFactory.Documents.LastUploadDate==new DateOnly(2026,12,10)
    && maintenanceFactory.Documents.LastUploadOrders.Select(order=>order.Id).SequenceEqual(new long[]{1,2}),
    "Guarda la misma fecha en la selección de órdenes");
var uploadedList=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente?"+pendingUploadQuery));
Check(!uploadedList.Contains("<td>Pendiente de subida</td>") && uploadedList.Contains(pendingStateOption),
    "La OC marcada desaparece del listado de pendientes y el estado filtrado se mantiene");
uploadFields["selection"]="[]";
Check((await maintenanceClient.PostAsync("/Seguimiento/oc-cliente/MarcarSubida",new FormUrlEncodedContent(uploadFields))).StatusCode==HttpStatusCode.BadRequest,
    "El marcado rechaza la selección vacía");
var guideForm=await maintenanceClient.GetStringAsync("/Seguimiento/guias/Registro?parentId=77&popup=true");
Check(guideForm.Contains("Fields[NumeroActa]")&&guideForm.Contains("Fields[FechaActa]")&&guideForm.Contains("OperationId")&&!guideForm.Contains("<!DOCTYPE html>"),"Registro de guía devuelve captura parcial para popup");
var formOperation=Guid.NewGuid();
var guideFields=new Dictionary<string,string>{["__RequestVerificationToken"]=await MaintenanceToken("/Seguimiento/guias/Registro?parentId=77"),["ParentId"]="77",["ParentVersion"]=Convert.ToBase64String(new byte[8]),["OperationId"]=formOperation.ToString(),["Fields[FechaActa]"]="2026-11-03",["Fields[NumeroActa]"]="GUIA-0007B",["Fields[Estado]"]="ACEPTADA",["ReturnUrl"]="https://externo.example"};
var savedGuide=await maintenanceClient.PostAsync("/Seguimiento/guias/Guardar?popup=true",new FormUrlEncodedContent(guideFields));
Check(savedGuide.StatusCode==HttpStatusCode.OK&&maintenanceFactory.Documents.Saves==1&&maintenanceFactory.Documents.LastOperation==formOperation&&!maintenanceFactory.Documents.LastPayload!.Contains("ACEPTADA")&&!(await savedGuide.Content.ReadAsStringAsync()).Contains("externo.example"),"Guía popup guarda campos permitidos con operación y retorno seguro");
guideFields["Fields[NumeroActa]"]="";
var invalidGuide=await maintenanceClient.PostAsync("/Seguimiento/guias/Guardar?popup=true",new FormUrlEncodedContent(guideFields));
Check((int)invalidGuide.StatusCode==422&&maintenanceFactory.Documents.Saves==1&&(await invalidGuide.Content.ReadAsStringAsync()).Contains(formOperation.ToString()),"Validación conserva operación y campos sin guardar");
guideFields.Remove("__RequestVerificationToken");
Check((await maintenanceClient.PostAsync("/Seguimiento/guias/Guardar",new FormUrlEncodedContent(guideFields))).StatusCode==HttpStatusCode.BadRequest,"Guardado documental sin antifalsificación se rechaza");
var editDocument=await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente/1/Editar");
Check(editDocument.Contains("MotivoCambio")&&editDocument.Contains("OriginalVersion")&&editDocument.Contains("OC-000A/01"),"Edición OC carga número externo, motivo y versión original");
var ocInformative=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente/Registro?parentId=77&popup=true"));
Check(ocInformative.Contains("hyt-document-context")&&ocInformative.Contains("hyt-internal-code")&&ocInformative.Contains("Número de presupuesto")&&ocInformative.Contains("PPTO-1")&&ocInformative.Contains("Estado del presupuesto")&&ocInformative.Contains("Aceptada")&&!ocInformative.Contains("<select")&&!ocInformative.Contains("Revisión del presupuesto"),"OC popup muestra número en tarjeta y estado informativo sin selector de revisión");
Check(ocInformative.Contains("Fecha llegada OC") && !ocInformative.Contains("Fields[FechaEmisionOC]")
    && ocInformative.Contains("Fields[Cantidad]")
    && Regex.IsMatch(ocInformative, "<textarea[^>]+name=\"Fields\\[Observacion\\]\"[^>]+required"),
    "El popup de alta muestra llegada y cantidad y exige la descripción");
var ocAutomaticFields=new Dictionary<string,string>{["__RequestVerificationToken"]=await MaintenanceToken("/Seguimiento/oc-cliente/Registro?parentId=77"),["ParentId"]="77",["ParentVersion"]=Convert.ToBase64String(new byte[8]),["OperationId"]=Guid.NewGuid().ToString(),["Fields[RevisionId]"]="999",["Fields[NumeroOCCliente]"]="OC-AUTO",["Fields[Posicion]"]="010",["Fields[FechaEmisionOC]"]="2026-11-01",["Fields[FechaRecepcionOC]"]="2026-11-06",["Fields[Cantidad]"]="12,50",["Fields[Observacion]"]="Servicio de prueba"};
var ocAutomatic=await maintenanceClient.PostAsync("/Seguimiento/oc-cliente/Guardar?popup=true",new FormUrlEncodedContent(ocAutomaticFields));
Check(ocAutomatic.StatusCode==HttpStatusCode.OK&&System.Text.Json.JsonDocument.Parse(maintenanceFactory.Documents.LastPayload!).RootElement.GetProperty("RevisionId").GetInt64()==1&&System.Text.Json.JsonDocument.Parse(maintenanceFactory.Documents.LastPayload!).RootElement.GetProperty("Posicion").GetString()=="010","OC usa la revisión del servidor y conserva los ceros de la posición");
var ocStatePopup=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente/1/CambiarEstado?returnUrl=%2FSeguimiento%2Foc-cliente"));
Check(ocStatePopup.Contains("Fechas y responsables")&&ocStatePopup.Contains("Registrar cambio de estado")&&ocStatePopup.Contains("name=\"originalVersion\"")&&!ocStatePopup.Contains("<!DOCTYPE html>"),"Estado OC abre partial con trazabilidad, versiones y formulario de transición");
var ownValidation=GestionServicios.Application.Followup.DocumentFields.Validate(GestionServicios.Application.Followup.DocumentKind.Resolve("oc-cliente"),new Dictionary<string,string?>{["RevisionId"]="1",["NumeroOCCliente"]="000A",["FechaEmisionOC"]="2026-11-03",["FechaRecepcionOC"]="2026-11-03",["Importe"]="1.001"},null,false);
Check(ownValidation.Issues.Any(issue=>issue.Field=="Posicion")
    && ownValidation.Issues.Any(issue=>issue.Field=="Observacion")
    && !ownValidation.Values.ContainsKey("Importe")
    && !ownValidation.Values.ContainsKey("FechaEmisionOC"),
    "El alta de OC exige posición y descripción y usa solo la fecha de llegada");
var orderPayload=System.Text.Json.JsonDocument.Parse(maintenanceFactory.Documents.LastPayload!).RootElement;
Check(orderPayload.GetProperty("Cantidad").GetDecimal()==12.50m
    && orderPayload.GetProperty("FechaRecepcionOC").GetString()=="2026-11-06",
    "El alta web acepta dos decimales con coma y envía la fecha de llegada");
var popupList=await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente");
Check(!popupList.Contains("hyt-action-registered"),"OC sin confirmación ni marcado conserva botones sin borde de registro");
Check(!popupList.Contains("/Seguimiento/confirmaciones/Registro?")&&!popupList.Contains("/OCCliente/1/Facturado"),"OC registrada oculta confirmación y facturación");
var workflowPermissions=repository.Account.Permissions;
repository.Account=repository.Account with{Permissions=workflowPermissions.Concat(["EJECUCION.CONSULTAR","EJECUCION.CREAR"]).Distinct().ToArray()};
var registeredOrder=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente"));
Check(registeredOrder.Contains(">Ejecutar</a>")&&registeredOrder.Contains("/Seguimiento/ejecucion/Registro?parentId=1"),"OC registrada abre la ejecución del mismo presupuesto");
var executedOrderHtml=await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente?state=EJECUTADO");
Check(executedOrderHtml.Contains("/Seguimiento/confirmaciones/Registro?")&&!executedOrderHtml.Contains("/OCCliente/1/Facturado"),
    "OC ejecutada habilita confirmación y oculta facturación");
repository.Account=repository.Account with{Permissions=workflowPermissions};
var originalDocumentPermissions = repository.Account.Permissions;
repository.Account=repository.Account with{Permissions=originalDocumentPermissions.Concat(["EJECUCION.CONSULTAR","EJECUCION.CREAR"]).Distinct().ToArray()};
var budgetBeforeSending=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Presupuestos"));
Check(budgetBeforeSending.Contains("/Seguimiento/guias/Registro?")&&!budgetBeforeSending.Contains("/Seguimiento/oc-cliente/Registro?"),
    "Registrado permite agregar la guía antes del envío y el alta de OC sigue esperando el envío");
maintenanceFactory.Budgets.ListState="ENVIADO";
var budgetWithGuide=await maintenanceClient.GetStringAsync("/Presupuestos");
Check(WebUtility.HtmlDecode(budgetWithGuide).Contains(">Fecha de envío</th>")&&budgetWithGuide.Contains("03/11/2026 14:35"),
    "Listado muestra fecha y hora de envío en la columna correspondiente");
Check(budgetWithGuide.Contains("data-document-open")&&WebUtility.HtmlDecode(budgetWithGuide).Contains("/Seguimiento/guias/Registro?"),"Listado presupuesto ofrece guía mediante popup");
Check(!budgetBeforeSending.Contains("/Seguimiento/ejecucion/Registro?")&&!budgetWithGuide.Contains("/Seguimiento/ejecucion/Registro?"),
    "Ejecución no ofrece alta con presupuesto Registrado ni Enviada");
Check((await maintenanceClient.GetAsync("/Seguimiento/ejecucion/Registro?parentId=78&popup=true")).StatusCode==HttpStatusCode.Conflict,
    "El acceso directo al alta de Ejecución también exige la aceptación");
maintenanceFactory.Budgets.ListState="APROBADO";
Check(WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Presupuestos")).Contains("/Seguimiento/ejecucion/Registro?") &&
    (await maintenanceClient.GetAsync("/Seguimiento/ejecucion/Registro?parentId=77&popup=true")).StatusCode==HttpStatusCode.OK,
    "Aceptada habilita Ejecución en el listado y el formulario");
var registeredDocumentPermissions=originalDocumentPermissions;
repository.Account=repository.Account with{Permissions=registeredDocumentPermissions.Concat(["EJECUCION.CONSULTAR"]).ToArray()};
maintenanceFactory.Budgets.RegisteredDocuments=true;
var registeredDocuments=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Presupuestos"));
Check(registeredDocuments.Contains(">Ejecución</th>")&&registeredDocuments.Contains("<td>04/11/2026</td>"),"Presupuestos muestra la fecha real de término en su columna de ejecución");
Check(Regex.Matches(registeredDocuments,"hyt-action-registered").Count==3&&registeredDocuments.Contains("/Seguimiento/guias/1")&&registeredDocuments.Contains("/Seguimiento/oc-cliente/1")&&registeredDocuments.Contains("/Seguimiento/ejecucion/1"),"Presupuesto resalta tres documentos registrados y enlaza fichas con detalle y adjuntos");
Check(registeredDocuments.Contains("/Seguimiento/guias/1/Editar?")&&registeredDocuments.Contains("/Seguimiento/oc-cliente/1/Editar?")&&registeredDocuments.Contains("popup=True",StringComparison.OrdinalIgnoreCase),"OC registrada desde presupuesto reutiliza edición popup y conserva señal de registro");
maintenanceFactory.Budgets.RegisteredDocuments=false;
maintenanceFactory.Budgets.ListState="BORRADOR";
repository.Account=repository.Account with{Permissions=registeredDocumentPermissions};
repository.Account=repository.Account with {Permissions=["GUIAS.CONSULTAR"]};
Check((await maintenanceClient.GetAsync("/Seguimiento/guias/Registro?parentId=77")).StatusCode==HttpStatusCode.Redirect,"Consulta de guías no concede permiso para registrar");
var storageRoot=Path.Combine(Path.GetTempPath(),"hyt-file-tests-"+Guid.NewGuid().ToString("N"));
try
{
    var storageConfiguration=new Microsoft.Extensions.Configuration.ConfigurationBuilder().AddInMemoryCollection(new Dictionary<string,string?>{["DocumentStorage:Root"]=storageRoot}).Build();
    var privateFiles=new GestionServicios.Web.Services.PrivateDocumentFileStore(storageConfiguration,maintenanceFactory.Services.GetRequiredService<IWebHostEnvironment>());
    var kindGuide=GestionServicios.Application.Followup.DocumentKind.Resolve("guias");
    var fileOperation=Guid.NewGuid();
    var pdfBytes=System.Text.Encoding.ASCII.GetBytes("%PDF-1.4\n1 0 obj<</Type/Catalog>>endobj\n%%EOF");
    Microsoft.AspNetCore.Http.FormFile Upload(byte[] data,string name)=>new(new MemoryStream(data),0,data.Length,"Attachment",name);
    var metadata=await privateFiles.SaveAsync(Upload(pdfBytes,"C:\\escaneados\\Guía 0007B.pdf"),kindGuide,fileOperation,CancellationToken.None);
    Check(metadata.NombreOriginal=="Guía 0007B.pdf"&&metadata.ClaveAlmacenamiento==fileOperation.ToString("N")+".pdf"&&metadata.TipoContenido=="application/pdf","Archivo privado usa nombre limpio, clave opaca y tipo verificado");
    Check((await privateFiles.ReadAsync(metadata,CancellationToken.None))!.SequenceEqual(pdfBytes),"Archivo recuperado conserva contenido y huella");
    await privateFiles.SaveAsync(Upload(pdfBytes,"Guía 0007B.pdf"),kindGuide,fileOperation,CancellationToken.None);
    Check(Directory.GetFiles(storageRoot).Length==1,"Reintento de archivo no crea duplicados ni deja temporales");
    async Task RejectedFile(Func<Task> action,string label)
    {
        try{await action();}catch(MaintenanceException){Check(true,label);return;}throw new InvalidOperationException(label);
    }
    await RejectedFile(()=>privateFiles.SaveAsync(Upload(System.Text.Encoding.ASCII.GetBytes("archivo ejecutable"),"falso.pdf"),kindGuide,Guid.NewGuid(),CancellationToken.None),"Extensión PDF no permite contenido de otro formato");
    var imageBytes=Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9Wl6mGsAAAAASUVORK5CYII=");
    var guideImage=await privateFiles.SaveAsync(Upload(imageBytes,"guia.png"),kindGuide,Guid.NewGuid(),CancellationToken.None);
    Check(guideImage.TipoContenido=="image/png" && (await privateFiles.ReadAsync(guideImage,default))!.SequenceEqual(imageBytes),"Guía acepta y recupera un PNG válido");
    await RejectedFile(()=>privateFiles.SaveAsync(Upload(pdfBytes,"guia.png"),kindGuide,Guid.NewGuid(),CancellationToken.None),"Guía valida el contenido de una imagen antes de cargarla");
    await RejectedFile(()=>privateFiles.SaveAsync(Upload(System.Text.Encoding.ASCII.GetBytes("%PDF-2.0 diferente"),"Guía.pdf"),kindGuide,fileOperation,CancellationToken.None),"Misma operación no puede reemplazar contenido privado previo");
    await File.WriteAllTextAsync(Path.Combine(storageRoot,metadata.ClaveAlmacenamiento),new string('x',pdfBytes.Length));
    await RejectedFile(()=>privateFiles.ReadAsync(metadata,CancellationToken.None),"Archivo físico alterado se rechaza por integridad");
    await RejectedFile(()=>privateFiles.ReadAsync(metadata with {ClaveAlmacenamiento="../fuera.pdf"},CancellationToken.None),"Referencia de archivo impide salir de la carpeta privada");
}
finally
{
    var resolvedStorage=Path.GetFullPath(storageRoot);var expectedParent=Path.GetFullPath(Path.GetTempPath()).TrimEnd(Path.DirectorySeparatorChar);
    if(Path.GetDirectoryName(resolvedStorage)!=expectedParent||!Regex.IsMatch(Path.GetFileName(resolvedStorage),@"^hyt-file-tests-[a-f0-9]{32}$"))throw new InvalidOperationException("Ruta de limpieza de pruebas no válida.");
    if(Directory.Exists(resolvedStorage))Directory.Delete(resolvedStorage,true);
}
repository.Account=repository.Account with {Permissions=["GUIAS.CONSULTAR","GUIAS.EDITAR"]};
using(var multipart=new MultipartFormDataContent())
{
    multipart.Add(new StringContent(await MaintenanceToken("/Seguimiento/guias/Registro?parentId=77")),"__RequestVerificationToken");
    multipart.Add(new StringContent("77"),"ParentId");multipart.Add(new StringContent(Convert.ToBase64String(new byte[8])),"ParentVersion");
    multipart.Add(new StringContent(Guid.NewGuid().ToString()),"OperationId");multipart.Add(new StringContent("2026-11-03"),"Fields[FechaActa]");multipart.Add(new StringContent("GUIA-0007B"),"Fields[NumeroActa]");
    multipart.Add(new ByteArrayContent(System.Text.Encoding.ASCII.GetBytes("%PDF-1.4\n%%EOF")),"Attachment","guia.pdf");
    var uploadResponse=await maintenanceClient.PostAsync("/Seguimiento/guias/Guardar?popup=true",multipart);
    Check(uploadResponse.StatusCode==HttpStatusCode.OK&&maintenanceFactory.Documents.LastFile is not null,"Carga multipart conserva archivo privado y envía metadatos al repositorio");
}
var recoveredFile=await maintenanceClient.GetAsync("/Seguimiento/guias/Archivos/100");
Check(recoveredFile.StatusCode==HttpStatusCode.OK&&recoveredFile.Content.Headers.ContentType?.MediaType=="application/pdf"&&(await recoveredFile.Content.ReadAsStringAsync()).StartsWith("%PDF-")&&recoveredFile.Headers.GetValues("X-Content-Type-Options").Single()=="nosniff","Visualización de adjunto requiere consulta y entrega tipo seguro");
var downloadFile=await maintenanceClient.GetAsync("/Seguimiento/guias/Archivos/100?download=true");
Check(downloadFile.Content.Headers.ContentDisposition?.DispositionType=="attachment","Adjunto privado permite descarga con nombre original");
repository.Account=repository.Account with {Permissions=["CLIENTES.CONSULTAR"]};
Check((await maintenanceClient.GetAsync("/Seguimiento/guias/Archivos/100")).StatusCode==HttpStatusCode.Redirect,"Archivo privado no se abre sin permiso del documento");
repository.Account=repository.Account with {Permissions=["GUIAS.CONSULTAR","GUIAS.EDITAR"]};
var statePage=await maintenanceClient.GetStringAsync("/Seguimiento/guias/1");
Check(!statePage.Contains("Registrar cambio de estado")&&!statePage.Contains("name=\"eventDate\"")&&!statePage.Contains("Guardar registro")&&statePage.Contains("<fieldset")&&statePage.Contains("NumeroActa"),"Consulta guía usa mismo formulario bloqueado sin flujo de estados");
var stateFields=new Dictionary<string,string>{["__RequestVerificationToken"]=await MaintenanceToken("/Seguimiento/guias/1"),["parentId"]="1",["parentVersion"]=Convert.ToBase64String(new byte[8]),["originalVersion"]=Convert.ToBase64String(new byte[8]),["operationId"]=Guid.NewGuid().ToString(),["state"]="ACEPTADA",["eventDate"]="2026-11-04",["responsible"]="Representante del cliente"};
Check((await maintenanceClient.PostAsync("/Seguimiento/guias/1/Estado",new FormUrlEncodedContent(stateFields))).StatusCode==HttpStatusCode.BadRequest&&maintenanceFactory.Documents.StateChanges==0,"Guía rechaza cambios de estado incluso con permiso de edición");
repository.Account=repository.Account with {Permissions=["GUIAS.CONSULTAR"]};
Check((await maintenanceClient.PostAsync("/Seguimiento/guias/1/Estado",new FormUrlEncodedContent(stateFields))).StatusCode==HttpStatusCode.Redirect,"Consulta documental no concede cambios de estado");
repository.Account=repository.Account with {Permissions=["PRESUPUESTOS.CONSULTAR","PRESUPUESTOS.EDITAR","OC_CLIENTE.CONSULTAR"]};
var emergencyDetails=await maintenanceClient.GetStringAsync("/Presupuestos/55");
Check(!emergencyDetails.Contains("name=\"NewState\"")&&!emergencyDetails.Contains("Revisiones del presupuesto")&&!emergencyDetails.Contains("Registrar cambio de estado"),"Consulta presupuesto oculta revisiones y reserva estado al listado");
Check((await maintenanceClient.GetAsync("/Presupuestos/55/Estado")).StatusCode==HttpStatusCode.Conflict&&
    (await maintenanceClient.GetAsync("/Presupuestos/56/Estado")).StatusCode==HttpStatusCode.Conflict,
    "Presupuestos de emergencia aceptados por OC no tienen cambio de estado manual");
Check(!(await maintenanceClient.GetStringAsync("/Presupuestos/57")).Contains("name=\"NewState\""),"Invitación con OC usa el estado automático");
var documentListPermissions=repository.Account.Permissions;
foreach(var (kind, permission) in new[]{("guias","GUIAS"),("oc-cliente","OC_CLIENTE")})
{
    foreach(var editable in new[]{false,true})
    {
        repository.Account=repository.Account with{Permissions=editable?[permission+".CONSULTAR",permission+".MODIFICAR"]:[permission+".CONSULTAR"]};
        var list=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Seguimiento/"+kind+"?search=prueba"));
        var rows=Regex.Match(list,@"<tbody>.*?</tbody>",RegexOptions.Singleline).Value;
        var consult=Regex.Match(rows,"<a[^>]+href=\"([^\"]+)\"[^>]*>Consultar</a>");
        var expectedPath="/Seguimiento/"+kind+"/1"+(editable?"/Editar":"");
        Check(consult.Success&&consult.Groups[1].Value.StartsWith(expectedPath+"?",StringComparison.Ordinal)&&
            consult.Groups[1].Value.Contains("popup=True",StringComparison.OrdinalIgnoreCase)&&
            Regex.Matches(rows,">Consultar</a>").Count==1&&!Regex.IsMatch(rows,">(Ver|Editar)</a>"),
            kind+" tiene un acceso Consultar según el permiso de edición");
        var record=await maintenanceClient.GetStringAsync(consult.Groups[1].Value);
        Check(record.Contains("Guardar registro")==editable&&!record.Contains("<!DOCTYPE html>")&&record.Contains("data-document-form"),
            kind+" abre su ficha en popup con el modo autorizado");
    }
}
repository.Account=repository.Account with{Permissions=documentListPermissions};
var confirmedList=await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente?state=CONFIRMADO");
Check(confirmedList.Contains("CONF-0001A")&&confirmedList.Contains("200.00")&&confirmedList.Contains("Confirmado")&&
    !confirmedList.Contains("name=\"confirmed\"")&&!confirmedList.Contains("name=\"pendingConfirmation\"")&&!confirmedList.Contains("name=\"pendingInvoice\""),
    "OC filtra por Confirmado y retira los filtros documentales duplicados");
Check((await maintenanceClient.GetAsync("/Seguimiento/oc-cliente?state=OTRO")).StatusCode==HttpStatusCode.BadRequest,"OC rechaza estados de filtro inválidos");
var turnstileHandler=new StubCloudflareHandler();using var turnstileHttp=new HttpClient(turnstileHandler);
var turnstileSettings=new GestionServicios.Web.Security.CloudflareTurnstileSettings{Enabled=true,SiteKey="sitekey-prueba",SecretKey="secret-prueba",AllowedHostnames=["hyt.test"]};
var testHost=new TestHostEnvironment();
var turnstileService=new GestionServicios.Web.Security.CloudflareTurnstileVerifier(turnstileHttp,Microsoft.Extensions.Options.Options.Create(turnstileSettings),testHost,TimeProvider.System);
string Challenge(bool success=true,string action="login",string hostname="hyt.test",DateTimeOffset? created=null)=>System.Text.Json.JsonSerializer.Serialize(new{success,action,hostname,challenge_ts=created??DateTimeOffset.UtcNow});
turnstileHandler.Payload=Challenge();
Check(await turnstileService.VerifyAsync("token-prueba",CancellationToken.None)&&turnstileHandler.Uri?.AbsoluteUri=="https://challenges.cloudflare.com/turnstile/v0/siteverify","Turnstile valida token con Siteverify, acción, dominio y fecha");
var requestsBefore=turnstileHandler.Requests;
Check(!await turnstileService.VerifyAsync(null,CancellationToken.None)&&!await turnstileService.VerifyAsync(new string('x',2049),CancellationToken.None)&&turnstileHandler.Requests==requestsBefore,"Turnstile rechaza token ausente o demasiado largo antes de llamar al servicio");
turnstileHandler.Payload=Challenge(action:"otro-formulario");Check(!await turnstileService.VerifyAsync("token",CancellationToken.None),"Turnstile rechaza token emitido para otra acción");
turnstileHandler.Payload=Challenge(hostname:"ajeno.test");Check(!await turnstileService.VerifyAsync("token",CancellationToken.None),"Turnstile rechaza dominio no autorizado");
turnstileHandler.Payload=Challenge(created:DateTimeOffset.UtcNow.AddMinutes(-6));Check(!await turnstileService.VerifyAsync("token",CancellationToken.None),"Turnstile rechaza desafío vencido");
turnstileHandler.Payload=Challenge(success:false);Check(!await turnstileService.VerifyAsync("token",CancellationToken.None),"Turnstile respeta rechazo del servicio");
turnstileHandler.Payload="JSON no válido";Check(!await turnstileService.VerifyAsync("token",CancellationToken.None),"Respuesta inválida de Turnstile no permite acceso");
turnstileHandler.Fail=true;Check(!await turnstileService.VerifyAsync("token",CancellationToken.None),"Fallo de red de Turnstile no omite la verificación");turnstileHandler.Fail=false;
turnstileSettings.Enabled=false;testHost.EnvironmentName="Production";
Check(turnstileService.Required&&!await turnstileService.VerifyAsync(null,CancellationToken.None),"Turnstile es obligatorio en producción aunque se intente desactivar");
var fakeR2=new FakeR2Objects();var r2Store=new GestionServicios.Web.Services.R2DocumentFileStore(fakeR2);var r2Kind=GestionServicios.Application.Followup.DocumentKind.Resolve("guias");
var r2Bytes=System.Text.Encoding.ASCII.GetBytes("%PDF-1.4\n%%EOF");var r2Operation=Guid.NewGuid();
Microsoft.AspNetCore.Http.FormFile R2Upload(byte[] data)=>new(new MemoryStream(data),0,data.Length,"Attachment","guia.pdf");
var r2Metadata=await r2Store.SaveAsync(R2Upload(r2Bytes),r2Kind,r2Operation,CancellationToken.None);
await r2Store.SaveAsync(R2Upload(r2Bytes),r2Kind,r2Operation,CancellationToken.None);
Check(fakeR2.Files.Count==1&&(await r2Store.ReadAsync(r2Metadata,CancellationToken.None))!.SequenceEqual(r2Bytes),"R2 conserva contenido, verifica huella y reutiliza reintento sin sobrescribir");
var rejectedR2=false;try{await r2Store.SaveAsync(R2Upload(System.Text.Encoding.ASCII.GetBytes("%PDF-2.0 alterado")),r2Kind,r2Operation,CancellationToken.None);}catch(MaintenanceException){rejectedR2=true;}
Check(rejectedR2&&fakeR2.Files.Count==1,"R2 no reemplaza un archivo existente con contenido diferente");
fakeR2.Files[r2Metadata.ClaveAlmacenamiento][0]=0;
var corruptR2=false;try{await r2Store.ReadAsync(r2Metadata,CancellationToken.None);}catch(MaintenanceException){corruptR2=true;}
Check(corruptR2,"R2 rechaza contenido alterado antes de entregarlo al usuario");
foreach(var code in new[]{"OC","GUIA","CONFIRMACION","PRESUPUESTO","SCTR"})
{
    var scopedKind=new GestionServicios.Application.Followup.DocumentKind("test",code,"Test","TEST");
    var scopedFolder=GestionServicios.Web.Services.DocumentUploadRules.Folder(code,"DOC 001/A");
    var scopedOperation=Guid.NewGuid();
    var scoped=await r2Store.SaveAsync(R2Upload(r2Bytes),scopedKind,scopedOperation,CancellationToken.None,scopedFolder);
    await r2Store.SaveAsync(R2Upload(r2Bytes),scopedKind,scopedOperation,CancellationToken.None,scopedFolder);
    Check(scoped.ClaveAlmacenamiento==scopedFolder+"/"+scopedOperation.ToString("N")+".pdf"&&(await r2Store.ReadAsync(scoped,CancellationToken.None))!.SequenceEqual(r2Bytes),"R2 organiza carpeta por número y conserva reintento/lectura: "+code);
}
foreach(var invalid in new[]{"../"+r2Operation.ToString("N")+".pdf","OCCliente/../"+r2Operation.ToString("N")+".pdf","Guia/A/B/"+r2Operation.ToString("N")+".pdf",r2Operation.ToString("N")+".pdf\n"})
{
    var rejectedPath=false;try{GestionServicios.Web.Services.DocumentUploadRules.Reference(invalid);}catch(MaintenanceException){rejectedPath=true;}
    Check(rejectedPath,"Referencia de archivo rechaza ruta fuera de estructura permitida");
}
Check(GestionServicios.Web.Services.DocumentUploadRules.Folder("FIRMA","")=="ConfigHYT/Firma","Firma usa carpeta exclusiva ConfigHYT/Firma");
Check(new GestionServicios.Web.Services.CloudflareR2Settings().BucketName=="hyt-documentos","Nombre predeterminado de bucket HYT coincide con el entorno de ejemplo");
await MaintenanceRevisionChecks.Run(Check);
await CaptchaChecks.Run(Check);
var cloudflareAccess=new TestAccessRepository();
using(var cloudflareFactory=new HytFactory(cloudflareAccess,true))
using(var cloudflareClient=cloudflareFactory.CreateClient(new WebApplicationFactoryClientOptions{BaseAddress=new Uri("https://localhost"),AllowAutoRedirect=false}))
{
    var loginWithWidget=await cloudflareClient.GetStringAsync("/Acceso");
    Check(loginWithWidget.Contains("cf-turnstile")&&loginWithWidget.Contains("data-action=\"login\"")&&!loginWithWidget.Contains("secret-prueba"),"Acceso renderiza widget público sin exponer la clave secreta");
    async Task<HttpResponseMessage> CloudflareLogin(string token)
    {
        var html=await cloudflareClient.GetStringAsync("/Acceso");var input=Regex.Match(html,"<input[^>]*name=\"__RequestVerificationToken\"[^>]*>").Value;
        var csrf=WebUtility.HtmlDecode(Regex.Match(input,"value=\"([^\"]+)\"").Groups[1].Value);
        return await cloudflareClient.PostAsync("/Acceso",new FormUrlEncodedContent(new Dictionary<string,string>{["__RequestVerificationToken"]=csrf,["UserName"]="operador",["Password"]=cloudflareAccess.Password,["cf-turnstile-response"]=token}));
    }
    var deniedChallenge=await CloudflareLogin("token-rechazado");
    Check(deniedChallenge.StatusCode==HttpStatusCode.OK&&cloudflareAccess.NameLookups==0,"Token Turnstile rechazado impide consultar y autenticar al usuario");
    cloudflareFactory.Turnstile.Payload=Challenge(hostname:"localhost");
    var verifiedLogin=await CloudflareLogin("token-valido");
    Check(verifiedLogin.StatusCode==HttpStatusCode.Redirect&&cloudflareAccess.NameLookups==1,"Acceso valida Turnstile en servidor antes de las credenciales");
}
repository.Account=repository.Account with {Permissions=["GUIAS.CONSULTAR","GUIAS.EDITAR","PRESUPUESTOS.CONSULTAR","OC_CLIENTE.CONSULTAR","EJECUCION.CONSULTAR","CONFIRMACIONES.CONSULTAR"]};
var guideWithEvidence=await maintenanceClient.GetStringAsync("/Seguimiento/guias/1");
Check(guideWithEvidence.Contains("data-hyt-download-name=\"guia.pdf\"")&&guideWithEvidence.Contains("/Seguimiento/guias/Archivos/100")&&guideWithEvidence.Contains("Descargar"),"Consulta muestra enlaces para recuperar el adjunto registrado");
Check(guideWithEvidence.Contains("/Seguimiento/oc-cliente/1")&&guideWithEvidence.Contains("/Seguimiento/ejecucion/1")&&guideWithEvidence.Contains("/Presupuestos/1"),"Ficha enlaza documentos del expediente con permiso de consulta");
var contextRead=await maintenanceClient.GetAsync("/Seguimiento/ejecucion/Expediente?parentId=1");
Check(contextRead.StatusCode==HttpStatusCode.Redirect&&contextRead.Headers.Location!.ToString().Contains("/Seguimiento/ejecucion/1"),"Consulta del expediente permite abrir ejecución sin permiso de editar");
Check((await maintenanceClient.GetAsync("/Seguimiento/ejecucion/Expediente?parentId=77")).StatusCode==HttpStatusCode.NotFound,"Documento aún no registrado no abre una ficha vacía");
var guidePopupRead=await maintenanceClient.GetStringAsync("/Seguimiento/guias/1?popup=true&returnUrl=/Presupuestos");
Check(!guidePopupRead.Contains("<!DOCTYPE html>")&&guidePopupRead.Contains("Editar registro")&&!guidePopupRead.Contains("Guardar registro")&&guidePopupRead.Contains("disabled=\"disabled\""),"Guía consulta en popup permite abrir edición y mantiene campos bloqueados");
var executionPopupRead=await maintenanceClient.GetStringAsync("/Seguimiento/ejecucion/1?popup=true");
Check(executionPopupRead.Contains("data-document-kind=\"EJECUCION\"")&&!executionPopupRead.Contains("Cambiar estado")&&!executionPopupRead.Contains("name=\"state\""),"Consulta ejecución reutiliza ficha de registro sin cambio de estado");
var guideEditNavigation=await maintenanceClient.GetStringAsync("/Seguimiento/guias/1/Editar?popup=true");
Check(!guideEditNavigation.Contains("Ver registro y estados")&&guideEditNavigation.Contains("Guardar registro")&&guideEditNavigation.Contains("Cancelar"),"Edición documental conserva guardar/cancelar sin enlace a registro y estados");
Check(guideEditNavigation.Contains("name=\"Attachment\"") && guideEditNavigation.Contains("accept=\".pdf,.png,.jpg,.jpeg\""),
    "Guía editable ofrece carga de PDF y fotos igual que OC");
repository.Account=repository.Account with {Permissions=["OC_CLIENTE.CONSULTAR","FACTURADO.CONSULTAR","FACTURADO.EDITAR"]};
var markForm=await maintenanceClient.GetStringAsync("/OCCliente/1/Facturado?popup=true");
Check(markForm.Contains("name=\"Series\"")&&markForm.Contains("Boleta (03)")&&!markForm.Contains("<!DOCTYPE html>"),"Facturado abre captura popup con tipos 01/03");
var markFields=new Dictionary<string,string>{["__RequestVerificationToken"]=await MaintenanceToken("/OCCliente/1/Facturado"),["OrderId"]="1",["OrderVersion"]=Convert.ToBase64String(new byte[8]),["OperationId"]=Guid.NewGuid().ToString(),["Date"]="2026-11-03",["Type"]="01",["Series"]="F001",["Number"]="000012A",["ReturnUrl"]="https://ajeno.example"};
var marked=await maintenanceClient.PostAsync("/OCCliente/1/Facturado?popup=true",new FormUrlEncodedContent(markFields));
Check(marked.StatusCode==HttpStatusCode.OK&&maintenanceFactory.InvoiceMarks.Saves==1&&maintenanceFactory.InvoiceMarks.Last?.Number=="000012A"&&!(await marked.Content.ReadAsStringAsync()).Contains("ajeno.example"),"Facturado MVC conserva número externo y retorno seguro");
markFields["Number"]="";
Check((int)(await maintenanceClient.PostAsync("/OCCliente/1/Facturado?popup=true",new FormUrlEncodedContent(markFields))).StatusCode==422&&maintenanceFactory.InvoiceMarks.Saves==1,"Facturado incompleto no llega al repositorio");
Check((await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente?state=CONFIRMADO")).Contains("/OCCliente/1/Facturado"),"OC confirmada y con guía habilita el botón de facturación según permiso");
maintenanceFactory.Documents.RichList=true;
var compactOc=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente"));
Check(!compactOc.Contains("<th scope=\"col\">Facturado</th>")&&compactOc.Contains("hyt-action-registered")&&!compactOc.Contains("<th scope=\"col\">Adjuntos de guía</th>")&&compactOc.Contains("<th scope=\"col\">Guía</th>"),"OC sin columna Facturado resalta el botón cuando existe comprobante vigente");
Check(!compactOc.Contains(">GUIA-0007B</a>"),"El número de guía requiere permiso de consulta");
repository.Account=repository.Account with {Permissions=["OC_CLIENTE.CONSULTAR","GUIAS.CONSULTAR"]};
var orderWithGuide=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente"));
Check(orderWithGuide.Contains("hyt-guide-link") && orderWithGuide.Contains("/Seguimiento/guias/1/Adjuntos")
    && orderWithGuide.Contains(">GUIA-0007B</a>"), "El número de guía abre la consulta de adjuntos");
repository.Account=repository.Account with {Permissions=["OC_CLIENTE.CONSULTAR","GUIAS.CONSULTAR","GUIAS.MODIFICAR","FACTURADO.CONSULTAR","FACTURADO.EDITAR"]};
var orderWithEditableGuide=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente"));
Check(orderWithEditableGuide.Contains("/Seguimiento/guias/1/Editar?") && orderWithEditableGuide.Contains(">GUIA-0007B</a>"),
    "El enlace a la guía conserva el modo de ficha que permite el perfil");
maintenanceFactory.InvoiceMarks.HasConfirmation=false;
var noConfirmationInvoice=await maintenanceClient.GetStringAsync("/OCCliente/2/Facturado?popup=true");
Check(noConfirmationInvoice.Contains("Registra primero la confirmación del cliente")&&noConfirmationInvoice.Contains("disabled=\"disabled\"")&&!noConfirmationInvoice.Contains("Guardar referencia"),"Formulario Facturado bloqueado sin confirmación vigente de cliente");
maintenanceFactory.InvoiceMarks.HasConfirmation=true;
var receiptSummary=await maintenanceClient.GetStringAsync("/OCCliente/1/Facturado/Consulta");
Check(receiptSummary.Contains("F001")&&receiptSummary.Contains("000012A")&&!receiptSummary.Contains("<form"),"Consulta de comprobante presenta datos sin edición");
maintenanceFactory.InvoiceMarks.IssuedDocumentId=123;
var issuedReferenceHtml=await maintenanceClient.GetStringAsync("/OCCliente/1/Facturado?popup=true");
Check(issuedReferenceHtml.Contains("Emisión de comprobantes")&&issuedReferenceHtml.Contains("000012A")&&
    issuedReferenceHtml.Contains("03/11/2026")&&issuedReferenceHtml.Contains("Operador")&&!issuedReferenceHtml.Contains("<form")&&
    !issuedReferenceHtml.Contains("Retirar el marcado"),"Facturado consulta un comprobante de Emisión sin controles de edición o retiro");
maintenanceFactory.InvoiceMarks.IssuedDocumentId=null;
repository.Account=repository.Account with {Permissions=["OC_CLIENTE.CONSULTAR","FACTURADO.CONSULTAR"]};
Check((await maintenanceClient.PostAsync("/OCCliente/1/Facturado",new FormUrlEncodedContent(markFields))).StatusCode==HttpStatusCode.Redirect,"Consulta de Facturado no concede edición");
Check((await maintenanceClient.GetAsync("/Seguimiento/guias/1/Adjuntos")).StatusCode==HttpStatusCode.Redirect,"Adjuntos de guía exigen su permiso de consulta");

repository.Account=repository.Account with {Permissions=["REPORTES.CONSULTAR","PRESUPUESTOS.CONSULTAR","OC_CLIENTE.CONSULTAR","CONFIRMACIONES.CONSULTAR","GUIAS.CONSULTAR"]};
foreach(var reportKind in GestionServicios.Application.Reporting.ReportKinds.All.Keys)
{
    var reportQuery = $"?kind={reportKind}&clientId=1&storeId=2";
    var reportHtml=await maintenanceClient.GetStringAsync($"/Reportes{reportQuery}&page=2");
    Check(reportHtml.Contains(GestionServicios.Application.Reporting.ReportKinds.IsWorksheet(reportKind)?"S/ 2,035.01":reportKind=="OC_CLIENTE"?"S/ 200.00":"S/ 236.00")&&reportHtml.Contains("20 por página")&&reportHtml.Contains("page=3")&&!reportHtml.Contains("<script>prueba</script>")&&maintenanceFactory.Reporting.Page==2,"Reporte HTML pagina, muestra moneda y codifica datos: "+reportKind);
    var reportPrint = WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Reportes/Imprimir"+reportQuery));
    var integral = reportKind is "PRESUPUESTO" or "OC_CLIENTE";
    var storeCell = integral ? "<small>D120 Centro</small>" : reportKind == "SEGUIMIENTO_OC" ? "<td>T108</td>" : "<td>Centro</td>";
    var storeFilter = integral ? "Tienda: D230 Tienda elegida" : "Tienda: Tienda elegida";
    Check(reportHtml.Contains(storeCell) && reportPrint.Contains(storeCell)
        && reportHtml.Contains(storeFilter) && reportPrint.Contains(storeFilter)
        && reportHtml.Contains("showFico=false", StringComparison.OrdinalIgnoreCase) == !integral,
        "Consulta e impresión usan el rótulo de tienda de "+reportKind);
}
var customerLookup = await maintenanceClient.GetStringAsync("/FiltrosExpediente/Opciones?search=Cliente");
var storeLookup = await maintenanceClient.GetStringAsync("/FiltrosExpediente/Opciones?clientId=1");
Check(customerLookup.Contains("Cliente elegido") && storeLookup.Contains("D230 Tienda elegida"), "Selector consulta clientes y tiendas del cliente");
var simpleStoreLookup = await maintenanceClient.GetStringAsync("/FiltrosExpediente/Opciones?clientId=1&showFico=false");
Check(simpleStoreLookup.Contains("Tienda elegida") && !simpleStoreLookup.Contains("D230"), "El selector de los cuadros ofrece la tienda con su nombre original");
foreach (var path in new[] { "/Presupuestos", "/Seguimiento/oc-cliente", "/Seguimiento/guias" })
{
    var filteredList = WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync(path + "?clientId=1&storeId=2"));
    var filteredPrint = WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync(path + "?print=true&search=prueba-reporte&clientId=1&storeId=2"));
    Check(filteredList.Contains("data-customer-store-filter") && filteredList.Contains("clientId=1") && filteredList.Contains("storeId=2")
        && filteredPrint.Contains("Cliente: Cliente elegido") && filteredPrint.Contains("Tienda: D230 Tienda elegida")
        && filteredPrint.Contains("<td>D120 Tienda</td>")
        && (path != "/Presupuestos" || filteredPrint.Contains("<td>Tienda</td>"))
        && (path.EndsWith("guias") || !filteredPrint.Contains(">Moneda</th>") &&
            filteredPrint.Contains(path == "/Presupuestos" ? "<td>S/ 100.00</td>" : "<td>S/ 200.00</td>")),
        "La grilla conserva el filtro y la impresión identifica el cliente y la tienda: " + path);
}
var trackingPrint=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Reportes/Imprimir?kind=SEGUIMIENTO_OC&clientId=1&storeId=2"));
var trackingExpected = new[] { "Cuadro de seguimiento de OC", ">1,500.00</td>", ">10/12/2026</td>", ">MCE</td>",
    "D120 T108 - POS010", "<td>T108</td>", "Cliente: Cliente elegido" };
var missingTracking = trackingExpected.Where(value => !trackingPrint.Contains(value, StringComparison.Ordinal)).ToArray();
Check(missingTracking.Length==0, "El cuadro imprime cantidad, fecha de subida, servicio, marcas y filtros"
    + (missingTracking.Length==0 ? "" : " · " + string.Join(", ", missingTracking)));
foreach (var reportKind in new[] { "OC_CLIENTE", "SEGUIMIENTO_OC", "CUADRO_ENVIO" })
{
    var reportQuery="?kind="+reportKind+"&"+pendingUploadQuery;
    var pendingReportList=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Reportes"+reportQuery));
    var pendingReport=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Reportes/Imprimir"+reportQuery));
    Check(pendingReportList.Contains(reportKind=="CUADRO_ENVIO" ? pendingStateOption : orderedPendingOptions)
        && pendingReport.Contains("Estado: Pendiente de subida a plataforma") && pendingReport.Contains("<td>Pendiente de subida</td>")
        && maintenanceFactory.Reporting.Filters is { PendingUpload: true, State: null },
        "El informe muestra, aplica e imprime el estado de subida pendiente: "+reportKind);
}
var budgetTracking=WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Reportes/Imprimir?kind=SEGUIMIENTO_PRESUPUESTO&clientId=1&storeId=2"));
Check(budgetTracking.Contains("Cuadro de seguimiento de presupuestos") &&
    budgetTracking.Contains("Fecha de emisión</th><th scope=\"col\">Mes</th><th scope=\"col\">Año") &&
    budgetTracking.Contains(">25/11/2026</td>") && budgetTracking.Contains("<td>NOVIEMBRE</td>") &&
    budgetTracking.Contains("<td>2026</td>") && budgetTracking.Contains(">30/10/2026</td>") &&
    budgetTracking.Contains("<td>-</td><td>Angel de prueba</td><td>-</td>") &&
    budgetTracking.Contains("Cliente: Cliente elegido") && budgetTracking.Contains("S/ 2,035.01"),
    "El cuadro de presupuestos imprime mes y año de emisión, ejecución aparte y guiones para documentos pendientes");
var filteredFullReport = WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Reportes/Imprimir?kind=OC_CLIENTE&clientId=1&storeId=2"));
Check(filteredFullReport.Contains("Cliente: Cliente elegido") && filteredFullReport.Contains("Tienda: D230 Tienda elegida") && filteredFullReport.Contains(">S/ 200.00</td>") && filteredFullReport.Contains(">Importe del presupuesto sin IGV</th>"),
    "El reporte completo imprime el cliente y la tienda seleccionados");
Check((await maintenanceClient.GetAsync("/Presupuestos?clientId=1&storeId=4")).StatusCode == HttpStatusCode.BadRequest,
    "Una tienda ajena al cliente se rechaza antes de consultar el listado");
var dispatchReport = WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Reportes?kind=CUADRO_ENVIO&clientId=1&storeId=2"));
Check(new[] { "Cuadro de envío", "Angel de prueba", "Luis de prueba", "25/11/2026", "D120", "<td>Centro</td>", "PS 4693",
    "2,035.01", "Desatoro de red de grasa", "30/11/2026", "NOVIEMBRE", ">2026</td>", "ACTA-01A" }
    .All(value => dispatchReport.Contains(value, StringComparison.Ordinal)), "Cuadro de envío muestra los datos solicitados y el número sin ceros");
Check(dispatchReport.Contains("data-dispatch-row") && dispatchReport.Contains("checked") &&
    dispatchReport.Contains("Imprimir selección"), "Cuadro de envío ofrece filas marcadas y una impresión de la selección");
repository.Account = repository.Account with { Permissions = repository.Account.Permissions.Append("GUIAS.CONSULTAR").ToArray() };
var dispatchToken = await MaintenanceToken("/Reportes?kind=CUADRO_ENVIO");
using var selectionResponse = await maintenanceClient.PostAsync("/Reportes/ImprimirCuadroEnvio",
    new FormUrlEncodedContent(new Dictionary<string,string>
    {
        ["__RequestVerificationToken"]=dispatchToken, ["from"]="2026-11-01", ["to"]="2026-11-30",
        ["search"]="Desatoro", ["state"]="APROBADO", ["type"]="EMERGENCIA", ["pendingGuide"]="true",
        ["excludedIds"]="1,21", ["clientId"]="1", ["storeId"]="2"
    }));
var dispatchSelection = WebUtility.HtmlDecode(await selectionResponse.Content.ReadAsStringAsync());
Check(selectionResponse.StatusCode==HttpStatusCode.OK && dispatchSelection.Contains("39 registros") &&
    dispatchSelection.Contains("Cliente: Cliente elegido") && dispatchSelection.Contains("Tienda: Tienda elegida") &&
    dispatchSelection.Contains("79,365.39") && dispatchSelection.Contains("fila 2.") &&
    !dispatchSelection.Contains("fila 1.") && !dispatchSelection.Contains("fila 21.") &&
    !dispatchSelection.Contains("data-dispatch-row") &&
    maintenanceFactory.Reporting.Filters is {Search:"Desatoro",State:"APROBADO",Type:"EMERGENCIA",PendingGuide:true,Export:true},
    "La impresión respeta filtros, omite exclusiones de varias páginas y recalcula totales");
var pendingOcView = WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Reportes?kind=PENDIENTES_OC"));
var pendingOcExpected = new[] { "Cuadro de pendientes de OC", "D120", "<td>Centro</td>", "PS 4693", "2,035.01", "30/11/2026",
    "NOVIEMBRE", "ACTA-01A", "Angel de prueba", "FALTA OC", "Imprimir selección" }
    .Where(value => !pendingOcView.Contains(value,StringComparison.Ordinal)).ToArray();
Check(pendingOcExpected.Length == 0, "Pendientes de OC muestra las columnas y permite seleccionar filas" + (pendingOcExpected.Length == 0 ? "" : ": " + string.Join(", ", pendingOcExpected)));
using var pendingOcPrint = await maintenanceClient.PostAsync("/Reportes/ImprimirCuadroEnvio",
    new FormUrlEncodedContent(new Dictionary<string,string>
    {
        ["__RequestVerificationToken"]=dispatchToken, ["kind"]="PENDIENTES_OC", ["excludedIds"]="1"
    }));
var pendingOcPrintHtml = WebUtility.HtmlDecode(await pendingOcPrint.Content.ReadAsStringAsync());
Check(pendingOcPrint.StatusCode==HttpStatusCode.OK && pendingOcPrintHtml.Contains("Cuadro de pendientes de OC") &&
    pendingOcPrintHtml.Contains("40 registros") && !pendingOcPrintHtml.Contains("fila 1."),
    "Pendientes de OC imprime su propia selección");
var hesView = WebUtility.HtmlDecode(await maintenanceClient.GetStringAsync("/Reportes?kind=PENDIENTES_HES"));
Check(new[] { "Cuadro de pendientes HES", "25/11/2026", "PS 4693", "Luis de prueba", "<td>Centro</td>",
    "2,035.01", "<th>Realizado</th>", "<td>SÍ</td>", "OC-0007B", "FALTA HES", "ACTA-01A", "Imprimir selección" }
    .All(value => hesView.Contains(value,StringComparison.Ordinal)), "Pendientes HES muestra encargado, OC, realizado, guía y selección");
using var hesPrint = await maintenanceClient.PostAsync("/Reportes/ImprimirCuadroEnvio",
    new FormUrlEncodedContent(new Dictionary<string,string>
    {
        ["__RequestVerificationToken"]=dispatchToken, ["kind"]="PENDIENTES_HES", ["excludedIds"]="1"
    }));
var hesPrintHtml = WebUtility.HtmlDecode(await hesPrint.Content.ReadAsStringAsync());
Check(hesPrint.StatusCode==HttpStatusCode.OK && hesPrintHtml.Contains("Cuadro de pendientes HES") &&
    hesPrintHtml.Contains("40 registros") && !hesPrintHtml.Contains("fila 1."),
    "Pendientes HES imprime su propia selección");
Check((await maintenanceClient.GetAsync("/Reportes?kind=INEXISTENTE")).StatusCode==HttpStatusCode.BadRequest,"Catálogo de reportes rechaza tipos arbitrarios");
repository.Account=repository.Account with {Permissions=["REPORTES.CONSULTAR"]};
Check((await maintenanceClient.GetAsync("/Reportes?kind=PRESUPUESTO")).StatusCode==HttpStatusCode.Redirect,"Reporte exige además permiso del documento fuente");
repository.Account=repository.Account with {Permissions=["REPORTES.CONSULTAR","PRESUPUESTOS.CONSULTAR","OC_CLIENTE.CONSULTAR"]};
var dashboardHtml=await maintenanceClient.GetStringAsync("/");
Check(Regex.IsMatch(dashboardHtml,@"href=""/Reportes(?:\?[^""]*)?""[^>]*>Consultar reportes</a>")&&!Regex.IsMatch(dashboardHtml,@"href=""/Reportes/Imprimir[^""]*""[^>]*>Consultar reportes</a>"),"Acceso Consultar reportes del dashboard genera ruta de filtros, no impresión");
var reportsNavigation=await maintenanceClient.GetAsync("/modulo/reportes");
Check(reportsNavigation.StatusCode==HttpStatusCode.Redirect&&reportsNavigation.Headers.Location?.OriginalString=="/Reportes","Menú Reportes redirige a consulta y nunca a impresión");
Check(dashboardHtml.Contains("Resumen de gestión")&&dashboardHtml.Contains("hyt-dashboard-data")&&dashboardHtml.Contains("36,000.00")&&dashboardHtml.Contains("USD")&&dashboardHtml.Contains("PEN"),"Inicio conecta indicadores y separa importes por moneda");
Check(dashboardHtml.Contains("data-chart=\"trend\"")&&dashboardHtml.Contains("data-chart=\"states\"")&&dashboardHtml.Contains("data-chart=\"donut\"")&&dashboardHtml.Contains("Consultar cifras de los gráficos"),"Dashboard ofrece curvas, columnas, dona y detalle accesible");
Check(dashboardHtml.Contains("Seguimiento de presupuestos") && dashboardHtml.Contains("data-coverage-select=\"acceptance\"") &&
    dashboardHtml.Contains("data-coverage-select=\"guide\"") && dashboardHtml.Contains("data-coverage-select=\"order\"") &&
    dashboardHtml.Contains("data-coverage-select=\"both\"") && dashboardHtml.Contains("Sin gu"),
    "Inicio ofrece el gráfico interactivo de aceptación, guía y OC");
Check((await maintenanceClient.GetAsync("/?from=2026-11-10&to=2026-11-01")).StatusCode==HttpStatusCode.BadRequest,"Dashboard rechaza rango de fechas invertido");
Check(dashboardHtml.Contains("data-chart-group")&&dashboardHtml.Contains("data-chart-series=\"Confirmaciones\"")&&dashboardHtml.Contains("data-chart-series=\"Marcados\"")&&!dashboardHtml.Contains("Primera confirmación")&&!dashboardHtml.Contains("Primer marcado")&&dashboardHtml.Contains("Expedientes por completar"),"Panel muestra Confirmación del cliente y Facturado sin denominaciones de primeros eventos");
Check((await maintenanceClient.GetAsync("/?queuePage=0")).StatusCode==HttpStatusCode.BadRequest&&(await maintenanceClient.GetAsync("/?client="+new string('x',201))).StatusCode==HttpStatusCode.BadRequest,"Dashboard valida página y longitud de filtros comerciales");
var readyBudgetHtml=await maintenanceClient.GetStringAsync("/Presupuestos?state=LISTA_FACTURAR");
Check(readyBudgetHtml.Contains("value=\"LISTA_FACTURAR\" selected")&&readyBudgetHtml.Contains("No Ganada")&&!readyBudgetHtml.Contains("Vencido"),"Filtro presupuesto admite Lista para Facturar desde el dashboard");
Check((await maintenanceClient.GetAsync("/Presupuestos?state=NO_EXISTE")).StatusCode==HttpStatusCode.BadRequest&&(await maintenanceClient.GetAsync("/Presupuestos?from=no-fecha")).StatusCode==HttpStatusCode.BadRequest,"Listado presupuesto rechaza estado inexistente y fecha inválida");
repository.Account=repository.Account with {Permissions=["PRESUPUESTOS.CONSULTAR","OC_CLIENTE.CONSULTAR","GUIAS.CONSULTAR","FACTURADO.CONSULTAR"]};
var kpiBudget=await maintenanceClient.GetStringAsync("/Presupuestos?page=2&type=EMERGENCIA&pendingGuide=true&pendingOrder=true");
Check(Regex.Matches(kpiBudget,"data-kpi-state=").Count==6&&kpiBudget.Contains(">41</strong>")&&!kpiBudget.Contains("Cliente (nombre)")&&!kpiBudget.Contains("Tienda (nombre)"),"KPI presupuesto incluye seis estados y total completo sin filtros comerciales separados");
Check(maintenanceFactory.Budgets.LastType=="EMERGENCIA"&&maintenanceFactory.Budgets.PendingGuide&&maintenanceFactory.Budgets.PendingOrder&&kpiBudget.Contains("pendingGuide=true")&&kpiBudget.Contains("pendingOrder=true"),"Filtros presupuesto llegan al repositorio y persisten al paginar");
Check((await maintenanceClient.GetAsync("/Presupuestos?type=OTRO")).StatusCode==HttpStatusCode.BadRequest&&(await maintenanceClient.GetAsync("/Presupuestos?pendingGuide=incorrecto")).StatusCode==HttpStatusCode.BadRequest,"Presupuesto rechaza tipo y check inválidos");
var kpiOrder=await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente?page=2&state=FACTURADO");
Check(Regex.Matches(kpiOrder,"data-kpi-state=").Count==4&&kpiOrder.Contains(">41</strong>")&&kpiOrder.Contains("state=FACTURADO")&&!kpiOrder.Contains("Cliente (nombre)")&&!kpiOrder.Contains("Tienda (nombre)"),"OC muestra cuatro KPI y conserva Estado en la paginación");
Check(kpiOrder.Contains("popovertarget=\"order-status-legend\"") &&
    kpiOrder.Contains("class=\"hyt-status-legend-title\">Estados de la OC del cliente") &&
    new[]{"Registrado","Ejecutado","Confirmado","Facturado"}.All(value=>kpiOrder.Contains($"<dt>{value}</dt>")),
    "Encabezado Estado de la OC incluye la leyenda de los cuatro pasos");
var kpiGuide=await maintenanceClient.GetStringAsync("/Seguimiento/guias");
Check(!kpiGuide.Contains("Cliente (nombre)")&&!kpiGuide.Contains("Tienda (nombre)")&&kpiGuide.Contains("/Seguimiento/guias/1/Adjuntos"),"Guía simplifica filtros y permite abrir adjuntos desde listado");
repository.Account=repository.Account with {Permissions=["OC_CLIENTE.CONSULTAR"]};
Check(!(await maintenanceClient.GetStringAsync("/Seguimiento/oc-cliente")).Contains("/OCCliente/1/Facturado"),"OC reserva la acción de facturación al permiso correspondiente");
repository.Account=repository.Account with {Permissions=["REPORTES.CONSULTAR","PRESUPUESTOS.CONSULTAR","OC_CLIENTE.CONSULTAR","GUIAS.CONSULTAR","CONFIRMACIONES.CONSULTAR","FACTURADO.CONSULTAR"]};
var integralReport=await maintenanceClient.GetStringAsync("/Reportes?kind=PRESUPUESTO&state=APROBADO&type=EMERGENCIA&pendingGuide=true&pendingOrder=true&search=Cliente&page=2");
Check(!integralReport.Contains("Cliente (nombre)")&&!integralReport.Contains("Tienda (nombre)")&&!integralReport.Contains("Seguimiento de OC")&&integralReport.Contains("name=\"state\"")&&integralReport.Contains("CONF-001")&&integralReport.Contains("F001-000012A")&&integralReport.Contains("Registro:"),"Reporte integral elimina filtros antiguos e incluye referencias y registro de relaciones");
Check(maintenanceFactory.Reporting.Filters is {State:"APROBADO",Type:"EMERGENCIA",PendingGuide:true,PendingOrder:true,Search:"Cliente"}&&integralReport.Contains("page=3")&&integralReport.Contains("pendingOrder=true"),"Filtros y pendientes de reporte se conservan en repositorio y paginación");
var integralPrint=await maintenanceClient.GetStringAsync("/Reportes/Imprimir?kind=OC_CLIENTE&state=EJECUTADO&pendingInvoice=true");
Check(maintenanceFactory.Reporting.Filters?.Export==true&&Regex.Matches(integralPrint,"<tr>").Count==42&&integralPrint.Contains("/images/logo-hyt.png")&&!integralPrint.Contains("hyt-sidebar")&&integralPrint.Contains("Pendiente de facturar")&&integralPrint.Contains("Ejecutado"),"HTML completo imprime más de 20 filas con logo, estado y filtros aplicados");
Check((await maintenanceClient.GetAsync("/Reportes?kind=OC_CLIENTE&state=APROBADO")).StatusCode==HttpStatusCode.BadRequest&&(await maintenanceClient.GetAsync("/Reportes?kind=PRESUPUESTO&type=OTRO")).StatusCode==HttpStatusCode.BadRequest,"Reporte valida estados de cada fuente y tipo de atención");
repository.Account=repository.Account with {Permissions=["REPORTES.CONSULTAR","OC_CLIENTE.CONSULTAR"]};
Check((await maintenanceClient.GetAsync("/Reportes/Imprimir?kind=OC_CLIENTE&pendingInvoice=true")).StatusCode==HttpStatusCode.Redirect,"Impresión respeta permisos de facturación pendiente");
var dashboardCalls=maintenanceFactory.Reporting.DashboardCalls;
repository.Account=repository.Account with {Permissions=["CLIENTES.CONSULTAR"]};
Check(!(await maintenanceClient.GetStringAsync("/")).Contains("hyt-dashboard-data")&&maintenanceFactory.Reporting.DashboardCalls==dashboardCalls,"Perfil sin reportes no consulta ni recibe indicadores");
using(var healthClient=factory.CreateClient(new WebApplicationFactoryClientOptions{BaseAddress=new Uri("https://localhost"),AllowAutoRedirect=false}))
{
    var health=await healthClient.GetAsync("/health/live");
    Check(health.StatusCode==HttpStatusCode.OK&&await health.Content.ReadAsStringAsync()=="ok","Sonda de vida pública confirma proceso sin exponer SQL ni secretos");
}
var proxyBuilder=Microsoft.AspNetCore.Builder.WebApplication.CreateBuilder(new Microsoft.AspNetCore.Builder.WebApplicationOptions{EnvironmentName="Production"});
proxyBuilder.Configuration["ReverseProxy:KnownProxy"]="";
var missingProxyRejected=false;
try{GestionServicios.Web.Security.ReverseProxyConfiguration.Configure(proxyBuilder);}catch(InvalidOperationException){missingProxyRejected=true;}
Check(missingProxyRejected,"Publicación rechaza proxy sin IP verificada");
proxyBuilder.Configuration["ReverseProxy:KnownProxy"]="172.30.0.1";
GestionServicios.Web.Security.ReverseProxyConfiguration.Configure(proxyBuilder);
using(var proxyServices=proxyBuilder.Services.BuildServiceProvider())
{
    var proxyOptions=proxyServices.GetRequiredService<Microsoft.Extensions.Options.IOptions<Microsoft.AspNetCore.Builder.ForwardedHeadersOptions>>().Value;
    Check(proxyOptions.ForwardLimit==1&&proxyOptions.RequireHeaderSymmetry&&proxyOptions.KnownIPNetworks.Count==0&&proxyOptions.KnownProxies.All(ip=>ip.Equals(System.Net.IPAddress.Parse("172.30.0.1"))||ip.Equals(System.Net.IPAddress.Parse("172.30.0.1").MapToIPv6())),"Solo proxy explícito puede proporcionar IP/protocolo de una solicitud");
}
var payrollAccess = new TestAccessRepository();
payrollAccess.Account = payrollAccess.Account with
{
    Permissions = ["PRESUPUESTOS.CONSULTAR", "CONFIGURACION.CONSULTAR", "CONFIGURACION.EDITAR", "REPORTES.IMPRIMIR", .. payrollPermissions]
};
var payrollR2 = new FakeR2Objects();
using var payrollFactory = new HytFactory(payrollAccess, r2Objects: payrollR2);
using var payrollClient = payrollFactory.CreateClient(new WebApplicationFactoryClientOptions
    { BaseAddress = new Uri("https://localhost"), AllowAutoRedirect = false });
async Task<HttpResponseMessage> PayrollPost(string path, Dictionary<string, string> fields, string? formPath = null)
{
    var html = await payrollClient.GetStringAsync(formPath ?? path);
    var token = Regex.Match(html, "name=\"__RequestVerificationToken\"[^>]*value=\"([^\"]+)\"");
    Check(token.Success, "Formulario con protección antifalsificación: " + path);
    fields["__RequestVerificationToken"] = WebUtility.HtmlDecode(token.Groups[1].Value);
    return await payrollClient.PostAsync(path, new FormUrlEncodedContent(fields));
}
Check((await PayrollPost("/Acceso", new() { ["UserName"] = "operador", ["Password"] = payrollAccess.Password })).StatusCode
    == HttpStatusCode.Redirect, "Inicio de sesión para Planillas");
Check((await payrollClient.GetAsync("/modulo/pagos-proveedores")).Headers.Location?.OriginalString == "/Planillas/PagosProveedores",
    "El menú Planillas enlaza al listado de pagos");
const string supplierListUrl = "/Proveedores?search=prueba";
const string supplierCreateUrl = "/Proveedores/Ficha?returnUrl=%2FProveedores%3Fsearch%3Dprueba";
string SupplierFormAction(string html) => WebUtility.HtmlDecode(Regex.Match(html,
    """<form(?=[^>]*class="[^"]*hyt-payroll-form)[^>]*action="([^"]+)"[^>]*>""").Groups[1].Value);
var supplierCreateHtml = await payrollClient.GetStringAsync(supplierCreateUrl);
Check(supplierCreateHtml.Contains(">Abonos</button>") && supplierCreateHtml.Contains(">Detracciones</button>") &&
    supplierCreateHtml.Contains("name=\"WithholdingAccount\"") && supplierCreateHtml.Contains("Banco de la Nación"),
    "La ficha de proveedor separa Abonos y Detracciones");
var supplierCreateAction = SupplierFormAction(supplierCreateHtml);
Check(supplierCreateAction.StartsWith("/Proveedores/Ficha?returnUrl=", StringComparison.Ordinal),
    "El formulario de alta genera la ruta de guardado en Proveedores. Ruta recibida: " + supplierCreateAction);
var supplierFields = new Dictionary<string, string>
{
    ["TaxId"] = "20000000001", ["Name"] = "Proveedor de prueba", ["Active"] = "true",
    ["Reference"] = "Obra Lima", ["PaymentDocument"] = "FACTURA",
    ["Bank"] = "Banco", ["Account"] = "000012345",
    ["EditWithholdingAccount"] = "true", ["WithholdingAccount"] = "00012345678"
};
using var incompleteSupplier = await PayrollPost(supplierCreateAction, new(supplierFields) { ["Account"] = "" }, supplierCreateUrl);
Check(incompleteSupplier.StatusCode == HttpStatusCode.OK &&
    WebUtility.HtmlDecode(await incompleteSupplier.Content.ReadAsStringAsync()).Contains("Completa el banco y el número de cuenta juntos."),
    "El formulario muestra la validación de cuenta bancaria sin error de ruta");
using var invalidWithholdingAccount = await PayrollPost(supplierCreateAction,
    new(supplierFields) { ["WithholdingAccount"] = "001X" }, supplierCreateUrl);
var invalidWithholdingHtml = WebUtility.HtmlDecode(await invalidWithholdingAccount.Content.ReadAsStringAsync());
Check(invalidWithholdingAccount.StatusCode == HttpStatusCode.OK && invalidWithholdingHtml.Contains("debe tener 11 dígitos") &&
    invalidWithholdingHtml.Contains("data-bank-error=\"true\""),
    "Un número inválido activa la pestaña Detracciones y muestra el error");
Check(supplierCreateHtml.Contains("name=\"Reference\"") && supplierCreateHtml.Contains("name=\"PaymentDocument\"") &&
    supplierCreateHtml.Contains("value=\"FACTURA\"") && supplierCreateHtml.Contains("value=\"RECIBO_HONORARIOS\"") &&
    supplierCreateHtml.Contains("value=\"LIBRE\""),
    "La ficha de proveedor ofrece la referencia y el desplegable de comprobante de pago");
using var missingPaymentDocument = await PayrollPost(supplierCreateAction,
    new(supplierFields) { ["PaymentDocument"] = "" }, supplierCreateUrl);
using var invalidPaymentDocument = await PayrollPost(supplierCreateAction,
    new(supplierFields) { ["PaymentDocument"] = "BOLETA" }, supplierCreateUrl);
Check(missingPaymentDocument.StatusCode == HttpStatusCode.OK && invalidPaymentDocument.StatusCode == HttpStatusCode.OK &&
    WebUtility.HtmlDecode(await missingPaymentDocument.Content.ReadAsStringAsync()).Contains("Selecciona el comprobante de pago.") &&
    WebUtility.HtmlDecode(await invalidPaymentDocument.Content.ReadAsStringAsync()).Contains("Selecciona el comprobante de pago."),
    "El proveedor exige un comprobante de pago válido");
using var createdSupplier = await PayrollPost(supplierCreateAction, supplierFields, supplierCreateUrl);
Check(createdSupplier.StatusCode == HttpStatusCode.Redirect && createdSupplier.Headers.Location?.OriginalString.StartsWith("/Proveedores/Ficha/1?", StringComparison.Ordinal) == true &&
    (await payrollClient.GetStringAsync(createdSupplier.Headers.Location)).Contains("Proveedor guardado."),
    "Alta de proveedor desde la ruta del formulario MVC");
const string supplierDetailsUrl = "/Proveedores/Ficha/1";
const string supplierEditUrl = supplierDetailsUrl + "/Editar";
var supplierList = await payrollClient.GetStringAsync(supplierListUrl);
var supplierConsult = ConsultLink(supplierList);
Check(supplierConsult.StartsWith(supplierEditUrl + "?", StringComparison.Ordinal) &&
    !Regex.IsMatch(supplierList, ">(Ver|Editar)</a>"),
    "El listado de proveedores ofrece solamente Consultar y abre en edición");
var supplierListText = WebUtility.HtmlDecode(supplierList);
Check(supplierListText.Contains("Proveedor de prueba (Obra Lima)") && supplierListText.Contains("Comprobante de pago") &&
    supplierListText.Contains(">Factura<"),
    "El listado de proveedores muestra la referencia junto a la razón social y el comprobante de pago");
var supplierDetails = await payrollClient.GetStringAsync(supplierDetailsUrl + "?returnUrl=%2FProveedores%3Fsearch%3Dprueba");
var supplierDetailsText = WebUtility.HtmlDecode(supplierDetails);
Check(supplierDetailsText.Contains("<p>Proveedor de prueba (Obra Lima)</p>") && supplierDetailsText.Contains("<dd>Obra Lima</dd>") &&
    supplierDetailsText.Contains("<dd>Factura</dd>") && supplierDetailsText.Contains("<dd>Proveedor de prueba</dd>"),
    "La ficha del proveedor muestra la razón social sin la referencia, la referencia y el comprobante de pago");
Check(supplierDetails.Contains("Editar registro") && !supplierDetails.Contains("Guardar proveedor") &&
    supplierDetails.Contains("00012345678") && !supplierList.Contains("00012345678") &&
    supplierDetails.Contains("href=\"/Proveedores?search=prueba\""),
    "Ver proveedor abre la ficha de consulta con Editar registro y conserva los filtros");
var supplierEdit = await payrollClient.GetStringAsync(supplierConsult);
Check(supplierEdit.Contains("value=\"Obra Lima\"") && Regex.IsMatch(supplierEdit, "<option value=\"FACTURA\" selected"),
    "La edición del proveedor conserva la referencia y el comprobante de pago");
Check(supplierEdit.Contains("Guardar proveedor") && supplierEdit.Contains("name=\"Version\"") &&
    supplierEdit.Contains("href=\"/Proveedores?search=prueba\""),
    "Consultar proveedor abre el formulario con versión y conserva el retorno filtrado");
var supplierEditAction = SupplierFormAction(supplierEdit);
Check(supplierEditAction.StartsWith(supplierDetailsUrl + "?returnUrl=", StringComparison.Ordinal),
    "El formulario de edición genera la ruta del proveedor existente");
using var updatedSupplier = await PayrollPost(supplierEditAction, new(supplierFields) { ["Version"] = Convert.ToBase64String(new byte[8]) }, supplierConsult);
Check(updatedSupplier.StatusCode == HttpStatusCode.Redirect &&
    (await payrollClient.GetStringAsync(updatedSupplier.Headers.Location!)).Contains("Proveedor guardado."),
    "Edición de proveedor desde la ruta del formulario MVC");
var supplierPermissions = payrollAccess.Account.Permissions;
payrollAccess.Account = payrollAccess.Account with { Permissions = ["PROVEEDORES.CONSULTAR"] };
var readOnlySupplierLink = ConsultLink(await payrollClient.GetStringAsync(supplierListUrl));
var readOnlySupplier = await payrollClient.GetStringAsync(readOnlySupplierLink);
Check(readOnlySupplierLink.StartsWith(supplierDetailsUrl + "?", StringComparison.Ordinal) &&
    !readOnlySupplier.Contains("Guardar proveedor") && !readOnlySupplier.Contains("Editar registro") &&
    !readOnlySupplier.Contains("000012345") && !readOnlySupplier.Contains("00012345678") &&
    (await payrollClient.GetAsync(supplierEditUrl)).StatusCode == HttpStatusCode.Redirect,
    "La consulta de proveedores respeta los permisos de edición y de datos bancarios");
payrollAccess.Account = payrollAccess.Account with { Permissions = supplierPermissions };
const string costsUrl = "/Presupuestos/1/CostosProveedores";
var supplierFilters = await payrollClient.GetStringAsync("/Planillas/PagosProveedores?status=PAGADOS&search=Servicio&from=2026-11-01&to=2026-11-09");
Check(supplierFilters.Contains("name=\"status\"") && supplierFilters.Contains("value=\"Servicio\"") &&
    supplierFilters.IndexOf("name=\"from\"", StringComparison.Ordinal) < supplierFilters.IndexOf("name=\"status\"", StringComparison.Ordinal)
    && supplierFilters.IndexOf("name=\"status\"", StringComparison.Ordinal) < supplierFilters.IndexOf("name=\"search\"", StringComparison.Ordinal),
    "Pagos presenta fechas, estado y búsqueda en ese orden");
const string costPopupUrl = costsUrl + "/Nuevo?popup=true";
Check(!(await payrollClient.GetStringAsync(costsUrl)).Contains("name=\"SupplierId\""),
    "El listado de costos no incluye el formulario");
var budgetLookup = await payrollClient.GetStringAsync("/Planillas/PagosProveedores/ElegirPresupuesto?popup=true");
Check(budgetLookup.Contains("data-document-title=\"Elegir presupuesto\"") && budgetLookup.Contains(costsUrl + "/Nuevo"),
    "La ayuda de pagos enlaza al registro del presupuesto seleccionado");
Check((await PayrollPost(costsUrl, new()
{
    ["OperationId"] = Guid.NewGuid().ToString(), ["SupplierId"] = "1", ["Description"] = "Instalación temporal",
    ["Amount"] = "1200", ["Currency"] = "PEN", ["popup"] = "true", ["returnUrl"] = "/Planillas/PagosProveedores?all=true"
}, costPopupUrl)).StatusCode == HttpStatusCode.OK, "Registro de un costo desde el pop-up");
const string paymentUrl = "/Planillas/PagosProveedores/1";
Check((await PayrollPost(paymentUrl, new()
{
    ["OperationId"] = Guid.NewGuid().ToString(), ["Amount"] = "500", ["Date"] = "2026-11-09", ["Reference"] = "ABONO-HTTP"
})).StatusCode == HttpStatusCode.Redirect, "Abono por formulario MVC");
var supplierWorkList = await payrollClient.GetStringAsync("/Planillas/PagosProveedores?status=TODOS");
var supplierWorkLink = ConsultLink(supplierWorkList);
Check(supplierWorkLink == paymentUrl && !supplierWorkList.Contains(">Ver</a>"),
    "Trabajos de Proveedores ofrece Consultar para abrir el detalle del costo");
var paymentHtml = await payrollClient.GetStringAsync(supplierWorkLink);
var supplierLookupText = WebUtility.HtmlDecode(await payrollClient.GetStringAsync(costsUrl + "/ElegirProveedor?popup=true"));
Check(supplierLookupText.Contains("<td>Proveedor de prueba (Obra Lima)</td>") &&
    supplierLookupText.Contains("data-supplier-name=\"Proveedor de prueba (Obra Lima) (20000000001)\"") &&
    WebUtility.HtmlDecode(supplierWorkList).Contains("Proveedor de prueba (Obra Lima)") &&
    WebUtility.HtmlDecode(paymentHtml).Contains("Proveedor de prueba (Obra Lima)"),
    "La ayuda de proveedores, Trabajos de Proveedores y el detalle del costo muestran la referencia junto a la razón social");
Check(paymentHtml.Contains("ABONO-HTTP") && paymentHtml.Contains("700") && paymentHtml.Contains("000012345"),
    "El detalle muestra el abono, el saldo y la cuenta autorizada");
const string providerQueue = "/Planillas/PagosPendientesProveedores";
const string pendingProviderQueue = providerQueue + "?status=PENDIENTES";
Check((await payrollClient.GetStringAsync(pendingProviderQueue)).Contains("Registrar pago"),
    "La bandeja permite abonar un trabajo con saldo");
using var settledProviderPayment = await PayrollPost(paymentUrl, new()
{
    ["OperationId"] = Guid.NewGuid().ToString(), ["Amount"] = "700", ["Date"] = "2026-11-09",
    ["Reference"] = "PAGO-TOTAL-HTTP", ["queue"] = "true", ["popup"] = "true",
    ["returnUrl"] = pendingProviderQueue
}, paymentUrl + "/RegistrarPago?popup=true");
Check(settledProviderPayment.StatusCode == HttpStatusCode.OK &&
    (await settledProviderPayment.Content.ReadAsStringAsync()).Contains(pendingProviderQueue),
    "El pago total desde la bandeja conserva el filtro de retorno");
var pendingAfterPayment = await payrollClient.GetStringAsync(pendingProviderQueue);
Check(pendingAfterPayment.Contains("Consultar abonos") && !pendingAfterPayment.Contains("Instalación temporal") &&
    (await payrollClient.GetStringAsync(paymentUrl)).Contains("PAGO-TOTAL-HTTP"),
    "El aviso enlaza al abono confirmado aunque el trabajo salga de los pendientes");
foreach (var paymentsUrl in new[] { providerQueue, providerQueue + "?status=PAGADOS" })
{
    var queueAfterPayment = WebUtility.HtmlDecode(await payrollClient.GetStringAsync(paymentsUrl));
    Check(queueAfterPayment.Contains("Instalación temporal") && queueAfterPayment.Contains("PAGADO") &&
        ConsultLink(queueAfterPayment) == paymentUrl && !queueAfterPayment.Contains("Registrar pago"),
        "Pagos a Proveedores muestra el trabajo pagado con la acción Consultar");
}
var paidQueueHtml = await payrollClient.GetStringAsync(providerQueue + "?status=PAGADOS");
var paidQueueReportLink = WebUtility.HtmlDecode(Regex.Match(paidQueueHtml,
    """<a(?=[^>]*target="_blank")[^>]*href="([^"]*print=true[^"]*)"[^>]*>Imprimir listado</a>""").Groups[1].Value);
Check(paidQueueReportLink.StartsWith(providerQueue + "?", StringComparison.Ordinal) && paidQueueReportLink.Contains("status=PAGADOS"),
    "Imprimir Pagos a Proveedores conserva el estado filtrado");
var paidQueueReport = WebUtility.HtmlDecode(await payrollClient.GetStringAsync(paidQueueReportLink));
Check(WebUtility.HtmlDecode(paidQueueHtml).Contains("Número de cuenta") && paidQueueHtml.Contains("000012345") &&
    paidQueueReport.Contains("Número de cuenta") && paidQueueReport.Contains("000012345") && paidQueueReport.Contains("Banco"),
    "Pagos a Proveedores muestra banco y cuenta al listar e imprimir");
var queueBankPermissions = payrollAccess.Account.Permissions;
payrollAccess.Account = payrollAccess.Account with { Permissions = queueBankPermissions.Where(permission => permission != "PROVEEDORES.CUENTA").ToArray() };
Check(!(await payrollClient.GetStringAsync(providerQueue)).Contains("000012345") &&
    !(await payrollClient.GetStringAsync(paidQueueReportLink)).Contains("000012345"),
    "Los datos bancarios de pagos se ocultan sin permiso al listar e imprimir");
payrollAccess.Account = payrollAccess.Account with { Permissions = queueBankPermissions };
const string paymentCancellationPath = paymentUrl + "/Abonos/1/Anular";
var payableDetails = await payrollClient.GetStringAsync(paymentUrl);
Check(payableDetails.Contains("Anular pago") && payableDetails.Contains(paymentCancellationPath),
    "El historial permite abrir la anulación de un abono registrado");
var cancellationForm = await payrollClient.GetStringAsync(paymentCancellationPath);
Check(cancellationForm.Contains("PAGO-TOTAL-HTTP") && cancellationForm.Contains("Confirmar anulación"),
    "La confirmación identifica el abono y requiere motivo");
using var missingCancellationReason = await PayrollPost(paymentCancellationPath, new() { ["reason"] = " " });
Check(missingCancellationReason.StatusCode == HttpStatusCode.OK &&
    (await missingCancellationReason.Content.ReadAsStringAsync()).Contains("300 caracteres"),
    "Anular un abono sin motivo vuelve al formulario");
using var cancelledSupplierPayment = await PayrollPost(paymentCancellationPath, new() { ["reason"] = "Importe ingresado por error" });
var cancelledPaymentDetails = await payrollClient.GetStringAsync(paymentUrl);
Check(cancelledSupplierPayment.StatusCode == HttpStatusCode.Redirect &&
    cancelledPaymentDetails.Contains("Importe ingresado por error") && cancelledPaymentDetails.Contains("Anulado") &&
    cancelledPaymentDetails.Contains("Registrar abono") && !cancelledPaymentDetails.Contains(">Anular pago</a>") &&
    (await payrollClient.GetStringAsync(pendingProviderQueue)).Contains("Registrar pago"),
    "Anular devuelve el saldo a pendientes y mantiene el abono en el historial");
var paymentEditor = payrollAccess.Account;
payrollAccess.Account = paymentEditor with { Permissions = ["PAGOS_PROVEEDOR.CONSULTAR"] };
using var deniedPaymentCancellation = await payrollClient.GetAsync(paymentCancellationPath);
Check(deniedPaymentCancellation.StatusCode is HttpStatusCode.Forbidden or HttpStatusCode.Redirect,
    "La anulación de pagos exige permiso de edición");
payrollAccess.Account = paymentEditor;
const string workerUrl = "/Planillas/Trabajadores/Ficha/1";
var workersListing = await payrollClient.GetStringAsync("/Planillas/Trabajadores");
var workerConsult = ConsultLink(workersListing);
var workerHtml = await payrollClient.GetStringAsync(workerConsult);
Check(workerConsult == workerUrl && workerHtml.Contains("Guardar trabajador") &&
    workersListing.Contains("Estado de cuenta") && !Regex.IsMatch(workersListing, ">(Ver|Editar)</a>"),
    "Consultar trabajador abre el formulario editable y conserva Estado de cuenta");
Check(workerHtml.Contains("name=\"CargoId\"") && workerHtml.Contains("Supervisor") &&
    workerHtml.Contains("name=\"MonthlySalary\"") && workerHtml.Contains("name=\"TotalMonthlySalary\""),
    "La ficha de personal en planilla ofrece cargo, sueldo base y sueldo total");
var positionsHtml = await payrollClient.GetStringAsync("/Planillas/Cargos");
var positionConsult = ConsultLink(positionsHtml);
Check(positionConsult == "/Planillas/Cargos/Ficha/1" && !Regex.IsMatch(positionsHtml, ">(Ver|Editar)</a>"),
    "El listado de cargos ofrece Consultar para la ficha existente");
Check((await payrollClient.GetStringAsync("/Planillas/Cargos/Ficha")).Contains("Guardar cargo"),
    "La ficha de alta contiene el formulario");
var editablePosition = await payrollClient.GetStringAsync(positionConsult);
Check(editablePosition.Contains("Supervisor") && editablePosition.Contains("Guardar cargo"),
    "Consultar cargo abre la ficha lista para guardar");
Check((await payrollClient.GetStringAsync("/Planillas/Obligaciones")).Contains("No hay obligaciones registradas"),
    "Pensiones muestra el estado vacío sin error");
Check((await payrollClient.GetAsync("/modulo/reportes-logisticos")).Headers.Location?.OriginalString == "/Logistica/Reportes",
    "Logística enlaza su pantalla de reportes");
var logisticsSuppliers = WebUtility.HtmlDecode(await payrollClient.GetStringAsync("/Logistica/Reportes?kind=PROVEEDORES&currency=PEN&search=PPTO-1"));
Check(logisticsSuppliers.Contains("PPTO-1") && logisticsSuppliers.Contains("Totales por moneda") &&
    logisticsSuppliers.Contains("Saldo") && logisticsSuppliers.Contains("Imprimir reporte"),
    "El reporte logístico de proveedores muestra abonos y saldo del presupuesto filtrado");
var logisticsWithholdings = WebUtility.HtmlDecode(await payrollClient.GetStringAsync(
    "/Logistica/Reportes?kind=DETRACCIONES&from=2026-11-01&to=2026-11-30&currency=PEN&search=F001-123&print=true"));
Check(logisticsWithholdings.Contains("F001-123") && logisticsWithholdings.Contains("Último pago"),
    "La impresión de detracciones aplica rango, moneda y comprobante");
const string pensionsUrl = "/Planillas/Obligaciones";
const string filteredPensionsUrl = pensionsUrl + "?month=2026-11&regime=ONP";
Check(WebUtility.HtmlDecode(await payrollClient.GetStringAsync(filteredPensionsUrl)).Contains("Trabajador ONP de prueba") &&
    !(await payrollClient.GetStringAsync(filteredPensionsUrl)).Contains("Trabajador de prueba"),
    "Pensiones filtra el detalle mensual de ONP");
var afpPensions = WebUtility.HtmlDecode(await payrollClient.GetStringAsync(pensionsUrl + "?month=2026-11&regime=AFP&entity=Prima%20AFP"));
Check(afpPensions.Contains("Trabajador de prueba") && !afpPensions.Contains("Trabajador ONP de prueba"),
    "Pensiones filtra trabajadores por administradora AFP");
Check(!afpPensions.Contains("AFP sin afiliados"), "Pensiones oculta administradoras AFP sin trabajadores");
using var pensionSaved = await PayrollPost(pensionsUrl + "/GuardarPlanificacion", new()
{
    ["month"] = "2026-11", ["rows[0].Include"] = "true", ["rows[0].Type"] = "ONP",
    ["rows[0].Entity"] = "ONP", ["rows[0].Aportes[0].Documento"] = "00000003",
    ["rows[0].Aportes[0].Aporte"] = "130.25", ["rows[0].Due"] = "2026-11-20"
}, filteredPensionsUrl);
Check(pensionSaved.StatusCode == HttpStatusCode.Redirect, "Pensiones guarda el importe mensual por entidad");
var pensionPending = await payrollClient.GetStringAsync(filteredPensionsUrl);
Check(pensionPending.Contains("rows[0].Aportes[0].Aporte") && pensionPending.Contains(">130.25</output>") &&
    !pensionPending.Contains("rows[0].Amount"), "Pensiones recupera el aporte editado y muestra solo lectura para el total");
Check(pensionPending.Contains("id=\"pension-plan-number\">000001</output>") &&
    pensionPending.Contains("class=\"hyt-table hyt-pay-plan-table\"") &&
    Regex.IsMatch(pensionPending, "<header[^>]*>[\\s\\S]*?Confirmar pago[\\s\\S]*?</header>"),
    "Pensiones muestra correlativo mensual, grilla estándar y confirmación en el encabezado");
using var rejectedPension = await PayrollPost(pensionsUrl + "/1/ConfirmarPago", new()
{
    ["month"] = "2026-11", ["regime"] = "ONP", ["Version"] = Convert.ToBase64String(new byte[8]),
    ["Date"] = "2099-11-18", ["Reference"] = "PENSION REINTENTO", ["Observation"] = "Revisar depósito"
}, filteredPensionsUrl);
var rejectedPensionHtml = WebUtility.HtmlDecode(await payrollClient.GetStringAsync(filteredPensionsUrl));
Check(rejectedPension.StatusCode == HttpStatusCode.Redirect &&
    rejectedPensionHtml.Contains("id=\"obligation-payment-1\" data-hyt-reopen=\"true\"") &&
    rejectedPensionHtml.Contains("La fecha de pago no puede ser posterior") &&
    rejectedPensionHtml.Contains("PENSION REINTENTO") && rejectedPensionHtml.Contains("Revisar depósito"),
    "Pensiones reabre la confirmación de la entidad y conserva los datos ante una fecha futura");
using (var pensionPayment = new MultipartFormDataContent())
{
    var token = Regex.Match(pensionPending, "name=\"__RequestVerificationToken\"[^>]*value=\"([^\"]+)\"");
    foreach (var field in new Dictionary<string, string>
    {
        ["__RequestVerificationToken"] = WebUtility.HtmlDecode(token.Groups[1].Value),
        ["month"] = "2026-11", ["regime"] = "ONP", ["Version"] = Convert.ToBase64String(new byte[8]),
        ["Date"] = "2026-11-18", ["Reference"] = "PENSION QA", ["Observation"] = "Pago previsional de prueba"
    })
        pensionPayment.Add(new StringContent(field.Value), field.Key);
    pensionPayment.Add(new ByteArrayContent("%PDF-1 cargo"u8.ToArray()), "Attachments", "pension-cargo.pdf");
    pensionPayment.Add(new ByteArrayContent("%PDF-1 constancia"u8.ToArray()), "Attachments", "pension-constancia.pdf");
    using var pensionPaid = await payrollClient.PostAsync(pensionsUrl + "/1/ConfirmarPago", pensionPayment);
    var pensionPaidHtml = WebUtility.HtmlDecode(await payrollClient.GetStringAsync(filteredPensionsUrl));
    Check(pensionPaid.StatusCode == HttpStatusCode.Redirect &&
        pensionPaid.Headers.Location?.OriginalString.Contains("regime=ONP") == true &&
        pensionPaidHtml.Contains("Pagos por entidad</h2>") && pensionPaidHtml.Contains("<h3>ONP</h3>") &&
        pensionPaidHtml.Contains("Pago previsional de prueba") &&
        pensionPaidHtml.Contains("pension-cargo.pdf") && pensionPaidHtml.Contains("pension-constancia.pdf") &&
        !pensionPaidHtml.Contains("obligation-payment-1"),
        "Pensiones confirma con observación y dos adjuntos y protege la fila pagada");
    Check(payrollR2.Files.Keys.Count(key => key.StartsWith("PagoPensiones/1/")) == 2 &&
        (await payrollClient.GetByteArrayAsync(pensionsUrl + "/1/DocumentoPago?month=2026-11&index=1"))
            .AsSpan().SequenceEqual("%PDF-1 constancia"u8),
        "Pensiones guarda archivos privados en la carpeta de la obligación y permite descargar el segundo");
}
var pensionReport = WebUtility.HtmlDecode(await payrollClient.GetStringAsync(filteredPensionsUrl + "&print=true"));
Check(pensionReport.Contains("Pensiones AFP y ONP") && pensionReport.Contains("Trabajador ONP de prueba") &&
    pensionReport.Contains("PENSION QA") && pensionReport.Contains("Pago previsional de prueba") &&
    !pensionReport.Contains("Prima AFP"),
    "La impresión de Pensiones respeta el régimen e incluye la evidencia textual del pago");
async Task VerifyPaymentAttachmentActions(string page, string label)
{
    var html = WebUtility.HtmlDecode(await payrollClient.GetStringAsync(page));
    var preview = Regex.Match(html, "<a href=\"([^\"]*DocumentoPago[^\"]*)\"[^>]*target=\"_blank\"[^>]*>Visualizar</a>");
    var download = Regex.Match(html, "<a href=\"([^\"]*DocumentoPago[^\"]*)\"[^>]*>Descargar</a>");
    Check(preview.Success && download.Success, label + " ofrece visualizar y descargar por separado");
    using var viewed = await payrollClient.GetAsync(preview.Groups[1].Value);
    using var downloaded = await payrollClient.GetAsync(download.Groups[1].Value);
    var previewBytes = await viewed.Content.ReadAsByteArrayAsync();
    var downloadBytes = await downloaded.Content.ReadAsByteArrayAsync();
    Check(viewed.StatusCode == HttpStatusCode.OK && downloaded.StatusCode == HttpStatusCode.OK &&
        viewed.Content.Headers.ContentDisposition?.DispositionType == "inline" &&
        downloaded.Content.Headers.ContentDisposition?.DispositionType == "attachment" &&
        viewed.Content.Headers.ContentType?.MediaType == "application/pdf" &&
        viewed.Headers.CacheControl?.NoStore == true &&
        previewBytes.SequenceEqual(downloadBytes),
        label + " conserva el adjunto privado y cambia su modo de entrega");
}
await VerifyPaymentAttachmentActions(filteredPensionsUrl, "Pensiones");
const string pensionReportUrl = "/Planillas/Reportes?kind=PENSIONES&month=2026-11&regime=ONP&status=PAGADA";
var pensionReporting = WebUtility.HtmlDecode(await payrollClient.GetStringAsync(pensionReportUrl));
await VerifyPaymentAttachmentActions(pensionReportUrl, "Reporte de Pensiones");
Check(pensionReporting.Contains("PENSION QA") && pensionReporting.Contains("Ver 2 adjuntos") &&
    pensionReporting.Contains("pension-constancia.pdf") && pensionReporting.Contains("Imprimir reporte"),
    "Reportes de Planillas lista la pensión pagada con sus archivos descargables");
Check(WebUtility.HtmlDecode(await payrollClient.GetStringAsync(pensionReportUrl + "&print=true")).Contains("PENSION QA"),
    "El reporte imprimible de Pensiones conserva los filtros y el pago");
var historicalPension = WebUtility.HtmlDecode(await payrollClient.GetStringAsync(pensionsUrl + "?month=2026-10&regime=ONP"));
Check(!historicalPension.Contains("PENSION QA"), "Pensiones conserva el pago en su propio período al cambiar de mes");
Check(workerHtml.Contains("Interbank") && workerHtml.Contains("AFP Integra"),
    "La ficha ofrece los catálogos de bancos y AFP");
const string sctrUrl = "/Planillas/SCTR";
Check((await payrollClient.GetStringAsync(sctrUrl)).Contains("Nueva póliza"), "SCTR ofrece acceso a su propia ficha");
Check((await PayrollPost(sctrUrl, new()
{
    ["Insurer"] = "Aseguradora temporal", ["Number"] = "WEB-SCTR", ["Coverage"] = "SALUD",
    ["From"] = "2026-11-01", ["To"] = "2026-11-25", ["WorkerIds[0]"] = "1", ["WorkerIds[1]"] = "2"
}, sctrUrl + "/Ficha")).StatusCode == HttpStatusCode.Redirect &&
    (await payrollClient.GetStringAsync(sctrUrl)).Contains("data-status=\"POR_VENCER\""),
    "SCTR guarda una selección múltiple y muestra su estado de vencimiento");
var sctrFiltered = await payrollClient.GetStringAsync(sctrUrl + "?estado=POR_VENCER&trabajador=SEGUNDO");
var policyConsultLink = ConsultLink(sctrFiltered);
Check(policyConsultLink == sctrUrl + "/Ficha/1" && !sctrFiltered.Contains(">Editar póliza</a>") &&
    (await payrollClient.GetStringAsync(policyConsultLink)).Contains("Guardar póliza"),
    "Consultar póliza enlaza a la ficha SCTR con el formulario de guardado");
Check(sctrFiltered.Contains("popovertarget=\"sctr-status-legend\"") &&
    sctrFiltered.Contains("popover=\"auto\"") &&
    new[] { "PROGRAMADA", "VIGENTE", "POR_VENCER", "VENCIDA" }.All(status =>
        sctrFiltered.Contains($"class=\"hyt-sctr-status\" data-status=\"{status}\"")) &&
    sctrFiltered.Contains("Quedan 31 días o más") && sctrFiltered.Contains("Quedan de 0 a 30 días"),
    "SCTR muestra la ayuda con los cuatro estados y sus plazos de vigencia");
Check(sctrFiltered.Contains("WEB-SCTR") && Regex.IsMatch(sctrFiltered, "aria-expanded=\"true\" aria-controls=\"sctr-workers-[0-9]+\"") && sctrFiltered.Contains("Segundo trabajador"),
    "SCTR combina filtros y despliega a los trabajadores cubiertos");
Check(!(await payrollClient.GetStringAsync(sctrUrl + "?estado=VENCIDA&trabajador=segundo")).Contains("WEB-SCTR"),
    "SCTR excluye una póliza cuando su estado no coincide");
const string policyFile = sctrUrl + "/1/Adjunto";
var policyForm = await payrollClient.GetStringAsync(sctrUrl + "/Ficha/1");
var sctrToken = Regex.Match(policyForm, "name=\"__RequestVerificationToken\"[^>]*value=\"([^\"]+)\"").Groups[1].Value;
var sctrPdfBytes = "%PDF-1.7 SCTR prueba"u8.ToArray();
async Task<HttpResponseMessage> UploadPolicy(string name, byte[] bytes)
{
    using var form = new MultipartFormDataContent
    {
        { new StringContent(WebUtility.HtmlDecode(sctrToken)), "__RequestVerificationToken" },
        { new StringContent(Guid.NewGuid().ToString()), "operationId" },
        { new ByteArrayContent(bytes), "attachment", name }
    };
    return await payrollClient.PostAsync(policyFile, form);
}
Check(!(await payrollClient.GetStringAsync(sctrUrl)).Contains("Descargar póliza"),
    "SCTR muestra la descarga únicamente si existe un adjunto");
using var invalidPolicyUpload = await UploadPolicy("malo.pdf", "archivo inválido"u8.ToArray());
Check(invalidPolicyUpload.StatusCode == HttpStatusCode.Redirect &&
    (await payrollClient.GetAsync(policyFile)).StatusCode == HttpStatusCode.NotFound, "SCTR valida la firma del archivo");
using var policyUpload = await UploadPolicy("poliza-sctr.pdf", sctrPdfBytes);
Check(policyUpload.StatusCode == HttpStatusCode.Redirect &&
    (await payrollClient.GetStringAsync(sctrUrl)).Contains("Descargar póliza"), "SCTR permite adjuntar y muestra la descarga");
var attachment = await payrollFactory.Services.GetRequiredService<IPayrollObligationsRepository>()
    .PolicyAttachmentAsync("test", 1, default);
Check(attachment?.ClaveAlmacenamiento.StartsWith("SCTR/1/", StringComparison.Ordinal) == true,
    "El adjunto SCTR usa el número interno como carpeta");
var originalPermissions = payrollAccess.Account.Permissions;
payrollAccess.Account = payrollAccess.Account with { Permissions = ["OBLIGACIONES.CONSULTAR"] };
using var policyDownload = await payrollClient.GetAsync(policyFile);
Check(policyDownload.StatusCode == HttpStatusCode.OK && policyDownload.Content.Headers.ContentDisposition?.FileName == "poliza-sctr.pdf" &&
    (await policyDownload.Content.ReadAsByteArrayAsync()).SequenceEqual(sctrPdfBytes) &&
    (await payrollClient.GetStringAsync(sctrUrl)).Contains("Descargar póliza") &&
    (await UploadPolicy("poliza-sctr.pdf", sctrPdfBytes)).StatusCode == HttpStatusCode.Redirect,
    "La consulta SCTR permite descargar el archivo y protege el adjunto contra edición");
payrollAccess.Account = payrollAccess.Account with { Permissions = originalPermissions };
const string planningUrl = "/Planillas/PlanificacionPagos";
var ctsPlanning = await payrollClient.GetStringAsync(planningUrl + "?frequency=CTS&year=2026&semester=1");
Check(ctsPlanning.Contains("datetime=\"2025-11-01\"") && ctsPlanning.Contains("datetime=\"2026-04-30\"") && ctsPlanning.Contains("Guardar planificación"),
    "CTS de mayo cruza el año y permite guardar el importe");
var gratuityPlanning = await payrollClient.GetStringAsync(planningUrl + "?frequency=GRATIF&year=2026&semester=2");
Check(gratuityPlanning.Contains("datetime=\"2026-07-01\"") && gratuityPlanning.Contains("datetime=\"2026-12-31\"") && gratuityPlanning.Contains("Importe para"),
    "Gratificaciones de diciembre muestra el semestre y el importe por trabajador");
var initialPlanningHtml = await payrollClient.GetStringAsync(planningUrl);
var planningToday = TimeZoneInfo.ConvertTime(payrollFactory.Clock.GetUtcNow(), TimeZoneInfo.FindSystemTimeZoneById("America/Lima"));
var initialWeek = DateOnly.FromDateTime(planningToday.DateTime);
while (initialWeek.DayOfWeek != DayOfWeek.Monday)
    initialWeek = initialWeek.AddDays(-1);
Check(initialPlanningHtml.Contains("data-loaded-frequency=\"SEMANAL\"") &&
    initialPlanningHtml.Contains($"data-loaded-from=\"{initialWeek:yyyy-MM-dd}\""),
    "La planificación abre por defecto la semana actual en Perú");
var firstHalfHtml = await payrollClient.GetStringAsync(planningUrl + "?frequency=QUINCENAL&month=2026-11&half=1");
var secondHalfHtml = await payrollClient.GetStringAsync(planningUrl + "?frequency=QUINCENAL&month=2026-11&half=2");
Check(firstHalfHtml.Contains("name=\"month\"") && firstHalfHtml.Contains("name=\"half\"") &&
    firstHalfHtml.Contains("datetime=\"2026-11-01\">1</time>") && firstHalfHtml.Contains("datetime=\"2026-11-15\">15 de noviembre de 2026</time>")
    && secondHalfHtml.Contains("datetime=\"2026-11-16\">16</time>") && secondHalfHtml.Contains("datetime=\"2026-11-30\">30 de noviembre de 2026</time>")
    && firstHalfHtml.Contains("min=\"2026-11-01\" max=\"2026-11-15\"")
    && secondHalfHtml.Contains("min=\"2026-11-16\" max=\"2026-11-30\""),
    "El selector de mes y quincena abre el período solicitado");
Check((await payrollClient.GetAsync(planningUrl + "?frequency=QUINCENAL&month=2026-11&half=3")).StatusCode ==
    HttpStatusCode.BadRequest, "Se rechaza una quincena inexistente");
var draftPlanningHtml = await payrollClient.GetStringAsync(planningUrl + "?frequency=SEMANAL&from=2026-11-09");
Check(draftPlanningHtml.Contains("Banco de prueba") && draftPlanningHtml.Contains("0000042"),
    "El listado de planificación presenta banco y número de cuenta autorizados");
Check(draftPlanningHtml.Contains("Precarga sin guardar") && draftPlanningHtml.Contains("Agregar abono") &&
    draftPlanningHtml.Contains("Bono") && !draftPlanningHtml.Contains("Agregar horas extra"),
    "La planificación ofrece abonos y conceptos en la precarga semanal");
Check(workerHtml.Contains("Conceptos habituales de planilla") && workerHtml.Contains("Bono"),
    "La ficha de trabajador ofrece los conceptos habituales");
const string conceptsUrl = "/Planillas/Conceptos";
var conceptList = await payrollClient.GetStringAsync(conceptsUrl + "?nature=ABONO&active=true&search=bono");
Check(conceptList.Contains("Bono") && !conceptList.Contains("Sistema de pensiones (AFP)"),
    "El maestro de conceptos combina búsqueda, naturaleza y estado");
var conceptConsult = ConsultLink(conceptList);
Check(conceptConsult.StartsWith(conceptsUrl + "/Ficha/", StringComparison.Ordinal) &&
    !Regex.IsMatch(conceptList, ">(Ver|Editar)</a>") &&
    (await payrollClient.GetStringAsync(conceptConsult)).Contains("Guardar concepto"),
    "Consultar concepto abre la ficha lista para guardar");
var payrollEditor = payrollAccess.Account;
payrollAccess.Account = payrollEditor with { Permissions = ["TRABAJADORES.CONSULTAR"] };
foreach (var (list, saveButton) in new[]
{
    ("/Planillas/Cargos", "Guardar cargo"),
    ("/Planillas/Trabajadores", "Guardar trabajador"),
    (conceptsUrl, "Guardar concepto")
})
{
    var readOnlyLink = ConsultLink(await payrollClient.GetStringAsync(list));
    Check(readOnlyLink.Length > 0 && !(await payrollClient.GetStringAsync(readOnlyLink)).Contains(saveButton),
        "Consultar abre solo lectura sin permiso de edición en " + list);
}
payrollAccess.Account = payrollEditor;
Check((await PayrollPost(conceptsUrl + "/Ficha", new()
{
    ["Name"] = "Reintegro", ["Nature"] = "ABONO", ["Calculation"] = "PORCENTAJE", ["Active"] = "true"
}, conceptsUrl + "/Ficha")).StatusCode == HttpStatusCode.Redirect, "El maestro registra un concepto con valor opcional");
var savePlanResponse = await PayrollPost(planningUrl, new()
{
    ["Frequency"] = "SEMANAL", ["From"] = "2026-11-09", ["Lines[0].TrabajadorId"] = "1",
    ["Lines[0].Base"] = "350", ["Lines[0].MinutosExtra"] = "60",
    ["Lines[0].ImporteExtra"] = "50", ["Lines[0].Descuento"] = "25",
    ["Lines[0].Ajustes[0].Tipo"] = "EXTRA", ["Lines[0].Ajustes[0].Fecha"] = "2026-11-10",
    ["Lines[0].Ajustes[0].Concepto"] = "Trabajo de prueba", ["Lines[0].Ajustes[0].Horas"] = "1",
    ["Lines[0].Ajustes[0].Importe"] = "50", ["Lines[0].Ajustes[1].Tipo"] = "DESCUENTO",
    ["Lines[0].Ajustes[1].Fecha"] = "2026-11-11", ["Lines[0].Ajustes[1].Concepto"] = "Cargo de prueba",
    ["Lines[0].Ajustes[1].Horas"] = "0", ["Lines[0].Ajustes[1].Importe"] = "25"
});
Check(savePlanResponse.StatusCode == HttpStatusCode.Redirect &&
    (await payrollClient.GetStringAsync(planningUrl + "?frequency=SEMANAL&from=2026-11-09")).Contains("375.00"),
    "La pantalla registra y vuelve a cargar la planificación");
const string telecreditSettingsUrl = "/Configuracion/HYT/Telecredito";
Check(workerHtml.Contains("name=\"GivenNames\"") && workerHtml.Contains("name=\"Surnames\""),
    "La ficha muestra campos separados para nombres y apellidos");
Check((await PayrollPost("/Planillas/Trabajadores/Ficha", new()
{
    ["Document"] = "00001000", ["GivenNames"] = "Ana María", ["Surnames"] = "Pérez Ñahui",
    ["MonthlySalary"] = "1200", ["TotalMonthlySalary"] = "2000",
    ["Kind"] = "PLANILLA", ["StartDate"] = "2026-11-10", ["Active"] = "true",
    ["EditTelecredit"] = "true", ["Bank"] = "BCP", ["Account"] = "19100000000034",
    ["EditCtsAccount"] = "true", ["BancoCts"] = "BCP", ["CuentaCts"] = "191-00000000-0-34",
    ["CciCts"] = "00219100000000000034"
})).StatusCode == HttpStatusCode.Redirect, "La ficha registra un trabajador con nombres y apellidos separados");
var workerRepository = (TestPayrollRepository)payrollFactory.Services.GetRequiredService<IWorkersRepository>();
Check(workerRepository.LastWorkerInput is { MonthlySalary: 1200m, TotalMonthlySalary: 2000m, UpdateTotalMonthlySalary: true },
    "La ficha guarda por separado el sueldo base y el sueldo total mensual");
Check(workerRepository.LastWorkerInput is { UpdateTelecreditAccount: true, Telecredit: { AccountType: "A", Currency: "PEN" } },
    "La ficha asigna ahorros en soles para BCP sin seleccionar tipo ni moneda");
Check((await PayrollPost("/Planillas/Trabajadores/Ficha", new()
{
    ["Document"] = "00001001", ["GivenNames"] = "Ana", ["Surnames"] = "Pérez",
    ["Kind"] = "PLANILLA", ["StartDate"] = "2026-11-10", ["Active"] = "true",
    ["EditTelecredit"] = "true", ["Bank"] = "Interbank", ["Cci"] = "00300000000000000001"
})).StatusCode == HttpStatusCode.Redirect &&
    workerRepository.LastWorkerInput is { Cci: "00300000000000000001", Telecredit: { AccountType: null, Currency: "PEN" } },
    "La ficha guarda el CCI para otro banco y asigna soles");
Check(Regex.IsMatch(workerHtml, "name=\"Document\"[\\s\\S]*?name=\"BcpDocumentType\"[\\s\\S]*?name=\"GivenNames\"") &&
    !workerHtml.Contains("name=\"BcpDocument\"") && !workerHtml.Contains("name=\"BcpAccountType\"") &&
    !workerHtml.Contains("name=\"BcpCurrency\"") &&
    WebUtility.HtmlDecode(workerHtml).Contains("N.º Documento") && !workerHtml.Contains("Identidad para Telecr"),
    "La ficha muestra el tipo junto al único número de documento");
Check((await payrollClient.GetStringAsync("/Configuracion/HYT")).Contains(telecreditSettingsUrl),
    "Configuración HYT enlaza al mantenimiento de Telecrédito");
const string budgetNumberUrl = "/Configuracion/HYT/CorrelativoPresupuesto";
Check((await payrollClient.GetStringAsync("/Configuracion/HYT")).Contains(budgetNumberUrl),
    "Configuración HYT enlaza al ajuste de correlativo");
var budgetNumberHtml = await payrollClient.GetStringAsync(budgetNumberUrl);
Check(budgetNumberHtml.Contains("data-minimum=\"1\"") && budgetNumberHtml.Contains("budget-number-preview"),
    "El ajuste muestra el mínimo y la vista previa");
using var missingBudgetNumberReason = await PayrollPost(budgetNumberUrl, new() { ["AttentionType"] = "EMERGENCIA", ["Next"] = "1843" });
Check(WebUtility.HtmlDecode(await missingBudgetNumberReason.Content.ReadAsStringAsync()).Contains("Escribe un motivo"),
    "El formulario de correlativo requiere motivo");
using var savedBudgetNumber = await PayrollPost(budgetNumberUrl, new() { ["AttentionType"] = "EMERGENCIA", ["Next"] = "1843", ["Reason"] = "Inicio en HYT" });
Check(savedBudgetNumber.StatusCode == HttpStatusCode.Redirect &&
    (await payrollClient.GetStringAsync(budgetNumberUrl)).Contains("data-minimum=\"1843\""),
    "El formulario guarda y vuelve a mostrar el siguiente correlativo");
var invitationSeries = await payrollClient.GetStringAsync(budgetNumberUrl + "?attentionType=INVITACION");
Check(invitationSeries.Contains("data-prefix=\"PPTO\"") && invitationSeries.Contains("data-minimum=\"1\""),
    "Configurar PS deja intacto el correlativo PPTO");
using var currencyMismatch = await PayrollPost(telecreditSettingsUrl, new()
{
    ["AccountType"] = "C", ["AccountNumber"] = "1911000152155", ["Currency"] = "PEN"
});
Check(WebUtility.HtmlDecode(await currencyMismatch.Content.ReadAsStringAsync()).Contains("El dígito 11 es 1. Selecciona Dólares"),
    "Telecrédito distingue la moneda de la longitud del número de cuenta");
Check((await PayrollPost(telecreditSettingsUrl, new()
{
    ["AccountType"] = "C", ["AccountNumber"] = "191-1000152055"
})).StatusCode == HttpStatusCode.Redirect, "Se guarda la cuenta de cargo BCP desde Configuración HYT");
var savedPlanningUrl = planningUrl + "?frequency=SEMANAL&from=2026-11-09";
var savedPlanningHtml = await payrollClient.GetStringAsync(savedPlanningUrl);
Check(Regex.IsMatch(savedPlanningHtml, "<button(?=[^>]*data-plan-open)(?=[^>]*data-hyt-record-action=\"view\")[^>]*>Ver ajustes</button>"),
    "Los botones con etiqueta Ver y texto adicional también usan el icono de consulta");
Check(Regex.IsMatch(savedPlanningHtml, "data-plan-inline-list=\"abonos\"[\\s\\S]*?10/11/2026[\\s\\S]*?Trabajo de prueba[\\s\\S]*?50.00") &&
    Regex.IsMatch(savedPlanningHtml, "data-plan-inline-list=\"cargos\"[\\s\\S]*?11/11/2026[\\s\\S]*?Cargo de prueba[\\s\\S]*?25.00"),
    "El listado muestra ambos detalles en sus desplegables");
Check(Regex.IsMatch(savedPlanningHtml, "N.º Ítem</th><th scope=\"col\" class=\"hyt-numeric\">Incluir</th><th scope=\"col\">Trabajador</th><th scope=\"col\">Cargo</th>") &&
    savedPlanningHtml.Contains("<td>Supervisor</td>") &&
    savedPlanningHtml.Contains("class=\"hyt-payroll-summary-card hyt-payroll-period\"") &&
    savedPlanningHtml.Contains("id=\"pay-plan-number\">000001</output>") &&
    savedPlanningHtml.Contains(">Pendiente de pago</span>") && !savedPlanningHtml.Contains("pay-plan-payment-heading") &&
    Regex.IsMatch(savedPlanningHtml, "name=\"Lines\\[0\\]\\.Incluido\" value=\"true\" checked") &&
    Regex.IsMatch(savedPlanningHtml, "</tr>\\s*<tr class=\"hyt-row-detail\" id=\"plan-abonos-0\" hidden") &&
    Regex.IsMatch(savedPlanningHtml, "data-plan-footer=\"base\">350.00[\\s\\S]*?data-plan-footer=\"abonos\">50.00[\\s\\S]*?data-plan-footer=\"cargos\">25.00[\\s\\S]*?data-plan-footer=\"neto\">375.00"),
    "La planificación muestra correlativo, cargo, desgloses en sus propias filas y totales");
var printedPlanningHtml = await payrollClient.GetStringAsync(planningUrl + "/Reporte?frequency=SEMANAL&from=2026-11-09");
Check(Regex.IsMatch(printedPlanningHtml, "Trabajador de prueba[\\s\\S]*?hyt-report-pay-adjustment[\\s\\S]*?10/11/2026[\\s\\S]*?Trabajo de prueba[\\s\\S]*?50.00")
    && Regex.IsMatch(printedPlanningHtml, "hyt-report-pay-adjustment[\\s\\S]*?11/11/2026[\\s\\S]*?Cargo de prueba[\\s\\S]*?25.00"),
    "La impresión muestra los abonos y cargos debajo del trabajador");
Check(printedPlanningHtml.Contains("class=\"hyt-report-pay-card\"") &&
    printedPlanningHtml.Contains("class=\"hyt-report-pay-number\">000001</strong>") &&
    printedPlanningHtml.Contains("class=\"hyt-report-pay-status\">PENDIENTE</strong>") &&
    printedPlanningHtml.Contains("N.º Ítem") && printedPlanningHtml.Contains("<td>Supervisor</td>") &&
    printedPlanningHtml.Contains("Neto a pagar (S/)"),
    "El reporte de planificación incluye la tarjeta, correlativo y cargo");
Check(savedPlanningHtml.Contains("Exportar BCP") && savedPlanningHtml.Contains("pay-plan-bcp-PLANILLA")
    && savedPlanningHtml.Contains("pay-plan-bcp-EXTERNO"), "La planificación pendiente ofrece las dos descargas");
using var exportPlan = await PayrollPost(planningUrl, new()
{
    ["Frequency"] = "SEMANAL", ["From"] = "2026-11-09", ["Version"] = Convert.ToBase64String(new byte[8]),
    ["Lines[0].TrabajadorId"] = "1", ["Lines[0].Base"] = "375.10",
    ["Lines[1].TrabajadorId"] = "2", ["Lines[1].Base"] = "824.90",
    ["Lines[2].TrabajadorId"] = "3", ["Lines[2].Base"] = "200"
}, savedPlanningUrl);
Check(exportPlan.StatusCode == HttpStatusCode.Redirect, "Se guarda la planificación con ambos tipos de trabajador");
var exportHtml = await payrollClient.GetStringAsync(savedPlanningUrl);
var groupedReport = await payrollClient.GetStringAsync(planningUrl + "/Reporte?frequency=SEMANAL&from=2026-11-09");
Check(Regex.IsMatch(groupedReport,
        """<dl class="hyt-report-pay-totals"[\s\S]*?Total en planilla</dt>\s*<dd>S/ 575\.10</dd>[\s\S]*?Total externos</dt>\s*<dd>S/ 824\.90</dd>[\s\S]*?Total general</dt>\s*<dd>S/ 1,400\.00</dd>""") &&
    Regex.IsMatch(WebUtility.HtmlDecode(groupedReport),
        """Trabajadores en planilla</th>[\s\S]*?Rojas Flores[\s\S]*?Total en planilla</th>[\s\S]*?575\.10</td>[\s\S]*?Trabajadores externos</th>[\s\S]*?López Díaz[\s\S]*?Total externos</th>[\s\S]*?824\.90</td>[\s\S]*?Total general</th>[\s\S]*?1,400\.00</td>"""),
    "El reporte agrupa planilla y externos, muestra sus subtotales y resume el neto en las tarjetas");
Check(Regex.Matches(groupedReport, """<tr class="hyt-report-pay-worker-row">""").Count == 3 &&
    Regex.IsMatch(groupedReport, """hyt-report-pay-net"><strong>375\.10</strong>""") &&
    Regex.IsMatch(printedPlanningHtml, """<tr class="hyt-report-pay-adjustment">"""),
    "El reporte destaca el neto en la fila del trabajador y conserva el estilo separado de los ajustes");
string ExportDialog(string html, string kind) =>
    Regex.Match(html, $"""<dialog id="pay-plan-bcp-{kind}"[\s\S]*?</dialog>""").Value;
bool ExportWorkerChecked(string html, int workerId) =>
    Regex.IsMatch(html, $"""name="SelectedWorkerIds" value="{workerId}"\s+checked(?:=|\s|>)""");
var payrollDialog = ExportDialog(exportHtml, "PLANILLA");
var feesDialog = ExportDialog(exportHtml, "EXTERNO");
Check(ExportWorkerChecked(payrollDialog, 1) &&
    ExportWorkerChecked(payrollDialog, 3) &&
    !payrollDialog.Contains("""name="SelectedWorkerIds" value="2" """.TrimEnd()) && payrollDialog.Contains(">575.10</output>") &&
    ExportWorkerChecked(feesDialog, 2) &&
    !feesDialog.Contains("""name="SelectedWorkerIds" value="1" """.TrimEnd()) && feesDialog.Contains(">824.90</output>"),
    "Cada pop-up precarga y marca los trabajadores de su tipo con sus netos guardados");
Check(payrollDialog.Contains("<td>BCP</td>") && feesDialog.Contains("<td>Interbank</td>"),
    "Los pop-ups muestran el banco de abono de cada trabajador");

Dictionary<string, string> ExportFields(string kind) => new()
{
    ["Frequency"] = "SEMANAL", ["From"] = "2026-11-09", ["PlanId"] = "1",
    ["Version"] = Convert.ToBase64String(new byte[8]), ["Kind"] = kind,
    ["ProcessDate"] = planningToday.ToString("yyyy-MM-dd"), ["Reference"] = "HABERES DE NOVIEMBRE", ["ValidateIdentity"] = "true"
};
foreach (var (kind, subtype, category, accountType, net) in new[]
{
    ("PLANILLA", 'X', "5TA", 'C', "00000000000375.10"),
    ("EXTERNO", '4', "4TA", 'B', "00000000000824.90")
})
{
    var fields = ExportFields(kind);
    fields["SelectedWorkerIds"] = kind == "PLANILLA" ? "1" : "2";
    using var download = await PayrollPost(planningUrl + "/Telecredito", fields, savedPlanningUrl);
    var bytes = await download.Content.ReadAsByteArrayAsync();
    var lines = Encoding.ASCII.GetString(bytes).Split("\r\n");
    Check(download.IsSuccessStatusCode && download.Content.Headers.ContentDisposition?.FileName?.Contains($"_{category}_") == true
        && bytes.All(b => b < 128) && lines.Length == 3 && lines[2].Length == 0
        && lines[0].Length == 113 && lines[0][1..7] == "000001" && lines[0][15] == subtype && lines[1].Length == 195
        && lines[1][1] == accountType && lines[1][177..194] == net && lines[1][194] == 'S',
        "Descarga TXT BCP con cabecera y abono del subtipo " + subtype);
}
var savingsPayment = new TelecreditPayment(
    1, "Trabajador de prueba", "1", "00000042", "BCP", "19100000000234", null, "A", "PEN", 650m, false);
var savingsBatch = new TelecreditBatch(
    1, new("C", "1911000152055", "PEN"), [savingsPayment]);
var processDay = new DateOnly(2026, 11, 18);
var savingsError = Telecredit.Generate(savingsBatch,
    "PLANILLA", processDay, processDay, "HABERES", false);
Check(savingsError.File is null && savingsError.Errors.Single().Contains("dígito 12 de la cuenta BCP de ahorros es 2"),
    "Telecrédito identifica el dígito de moneda inválido aunque el IDC esté desmarcado");
var validSavingsBatch = savingsBatch with { Abonos = [savingsPayment with { Cuenta = "19100000000034" }] };
var savingsExport = Telecredit.Generate(validSavingsBatch,
    "PLANILLA", processDay, processDay, "HABERES", false);
Check(savingsExport.File is { } savingsFile &&
    Encoding.ASCII.GetString(savingsFile.Bytes).Split("\r\n")[1] is { Length: 195 } savingsLine &&
    savingsLine[1] == 'A' && savingsLine[^1] == 'N',
    "Telecrédito exporta una cuenta de ahorros en soles y escribe N con el IDC desmarcado");
var defaultAccountBatch = savingsBatch with
{
    Abonos =
    [
        savingsPayment with { Cuenta = "19100000000034", TipoCuenta = null, Moneda = null },
        savingsPayment with { TrabajadorId = 2, Banco = "Interbank", Cuenta = null, Cci = "00300000000000000001", TipoCuenta = null, Moneda = null }
    ]
};
var defaultAccountExport = Telecredit.Generate(defaultAccountBatch, "PLANILLA", processDay, processDay, "HABERES", false);
Check(defaultAccountExport.File is { } defaultAccountFile &&
    Encoding.ASCII.GetString(defaultAccountFile.Bytes).Split("\r\n") is { Length: 4 } accountLines &&
    accountLines[1].StartsWith("2A19100000000034", StringComparison.Ordinal) &&
    accountLines[2].StartsWith("2B00300000000000000001", StringComparison.Ordinal),
    "Telecrédito aplica ahorros en soles y CCI a cuentas previas sin clasificación");
var legacyDollarBatch = savingsBatch with { Abonos = [savingsPayment with { Cuenta = "19100000000034", Moneda = "USD" }] };
Check(Telecredit.Generate(legacyDollarBatch, "PLANILLA", processDay, processDay, "HABERES", false).File is null,
    "Telecrédito rechaza una cuenta anterior registrada en dólares");
using var emptyExport = await PayrollPost(planningUrl + "/Telecredito", ExportFields("PLANILLA"), savedPlanningUrl);
Check(emptyExport.StatusCode == HttpStatusCode.UnprocessableEntity &&
    WebUtility.HtmlDecode(await emptyExport.Content.ReadAsStringAsync()).Contains("Selecciona al menos un trabajador"),
    "El servidor rechaza la descarga de un lote sin trabajadores marcados");
var anotherKind = ExportFields("PLANILLA");
anotherKind["SelectedWorkerIds"] = "2";
using var invalidSelection = await PayrollPost(planningUrl + "/Telecredito", anotherKind, savedPlanningUrl);
Check(invalidSelection.StatusCode == HttpStatusCode.Conflict, "La exportación rechaza un trabajador de otro tipo");
var wrongReference = ExportFields("PLANILLA");
wrongReference["SelectedWorkerIds"] = "3";
wrongReference["Reference"] = "NOVIEMBRE 2026";
using var failedExport = await PayrollPost(planningUrl + "/Telecredito", wrongReference, savedPlanningUrl);
var failedDialog = WebUtility.HtmlDecode(ExportDialog(await failedExport.Content.ReadAsStringAsync(), "PLANILLA"));
Check(failedExport.StatusCode == HttpStatusCode.UnprocessableEntity && failedDialog.Contains("sin números") &&
    failedDialog.Contains("data-hyt-reopen=\"true\"") &&
    ExportWorkerChecked(failedDialog, 3) &&
    !ExportWorkerChecked(failedDialog, 1),
    "Un dato inválido reabre el pop-up y conserva los trabajadores marcados");
Check(WebUtility.HtmlDecode(await payrollClient.GetStringAsync(savedPlanningUrl)).Contains("Planificación guardada"),
    "La exportación conserva la planificación pendiente");
var receiptUrl = planningUrl + "/1/ConstanciaAbono/1";
Check(!(await payrollClient.GetStringAsync(savedPlanningUrl)).Contains("Imprimir constancia de abono"),
    "La planificación pendiente oculta el icono de la constancia");
using var pendingReceipt = await payrollClient.GetAsync(receiptUrl);
Check(pendingReceipt.StatusCode == HttpStatusCode.UnprocessableEntity &&
    (await pendingReceipt.Content.ReadAsStringAsync()).Contains("Pago confirmado para el trabajador"),
    "La ruta directa impide imprimir una planificación pendiente");

await workerRepository.ConfirmPlanAsync("prueba", "SEMANAL", new(2026, 11, 9), new byte[8],
    new(2026, 11, 12), "OPERACION-8812", default);
var savedReceiptPermissions = payrollAccess.Account.Permissions;
payrollAccess.Account = payrollAccess.Account with { Permissions = ["PAGOS_PERSONAL.CONSULTAR"] };
var paidList = await payrollClient.GetStringAsync(savedPlanningUrl);
Check(paidList.Contains(receiptUrl) && paidList.Contains("""title="Imprimir constancia de abono" """.TrimEnd()),
    "La planificación pagada muestra el icono a quien tiene permiso de consulta");
using var printedReceipt = await payrollClient.GetAsync(receiptUrl);
var receiptHtml = WebUtility.HtmlDecode(await printedReceipt.Content.ReadAsStringAsync());
Check(printedReceipt.StatusCode == HttpStatusCode.OK && printedReceipt.Headers.CacheControl?.NoStore == true &&
    receiptHtml.Contains("CONSTANCIA DE ABONO DE REMUNERACIÓN") && receiptHtml.Contains("Trabajador de prueba") &&
    receiptHtml.Contains("HYT Servicios Generales de prueba") && receiptHtml.Contains("20655555551") &&
    receiptHtml.Contains("00000042") && receiptHtml.Contains("OPERACION-8812") && receiptHtml.Contains("S/ 375.10") &&
    receiptHtml.Contains("•••• 1097") && !receiptHtml.Contains("1910008791097") &&
    !receiptHtml.Contains("López Díaz") && !receiptHtml.Contains("Rojas Flores") && !receiptHtml.Contains("<nav"),
    "La constancia privada muestra solo el trabajador solicitado y enmascara el número de cuenta");
Check(receiptHtml.Contains("""data-report-auto-print="true" """.TrimEnd()) && receiptHtml.Contains("hyt-report-actions.js"),
    "La constancia válida activa la impresión al terminar de cargar");
using var incompleteReceipt = await payrollClient.GetAsync(planningUrl + "/1/ConstanciaAbono/3");
var incompleteHtml = WebUtility.HtmlDecode(await incompleteReceipt.Content.ReadAsStringAsync());
Check(incompleteReceipt.StatusCode == HttpStatusCode.UnprocessableEntity &&
    incompleteHtml.Contains("Número de cuenta de abono verificable") && !incompleteHtml.Contains("hyt-report-actions.js"),
    "La falta del número de cuenta impide imprimir y explica el motivo");
using var otherPlanReceipt = await payrollClient.GetAsync(planningUrl + "/2/ConstanciaAbono/1");
Check(otherPlanReceipt.StatusCode == HttpStatusCode.NotFound, "La constancia exige que el trabajador pertenezca al período solicitado");
payrollAccess.Account = payrollAccess.Account with { Permissions = ["TRABAJADORES.CUENTA"] };
using var deniedReceipt = await payrollClient.GetAsync(receiptUrl);
Check(deniedReceipt.StatusCode == HttpStatusCode.Forbidden ||
    deniedReceipt.Headers.Location?.OriginalString.Contains("/Denegado", StringComparison.Ordinal) == true,
    "El permiso bancario por sí solo no permite imprimir constancias");
payrollAccess.Account = payrollAccess.Account with { Permissions = savedReceiptPermissions };

using var excludedSave = await PayrollPost(planningUrl, new()
{
    ["Frequency"] = "SEMANAL", ["From"] = "2026-11-09", ["Version"] = Convert.ToBase64String(new byte[8]),
    ["Lines[0].TrabajadorId"] = "1", ["Lines[0].Base"] = "350", ["Lines[0].Incluido"] = "false"
}, savedPlanningUrl);
var excludedHtml = await payrollClient.GetStringAsync(savedPlanningUrl);
Check(excludedSave.StatusCode == HttpStatusCode.Redirect &&
    excludedHtml.Contains("data-plan-included=\"false\"") &&
    excludedHtml.Contains("data-plan-footer=\"neto\">0.00") &&
    !excludedHtml.Contains("data-plan-confirm-button"), "Al desmarcar, se conserva la fila y se excluye del total guardado");
using var gratuitySave = await PayrollPost(planningUrl, new()
{
    ["Frequency"] = "GRATIF", ["From"] = "2026-07-01",
    ["Lines[0].TrabajadorId"] = "1", ["Lines[0].Base"] = "317.45", ["Lines[0].Incluido"] = "true"
}, savedPlanningUrl);
Check(gratuitySave.StatusCode == HttpStatusCode.Redirect, "Gratificaciones guarda el importe ingresado");
const string savedGratuityUrl = planningUrl + "?frequency=GRATIF&from=2026-07-01";
foreach (var path in new[] { savedGratuityUrl, planningUrl + "/Reporte?frequency=GRATIF&from=2026-07-01" })
{
    var gratuityBankHtml = WebUtility.HtmlDecode(await payrollClient.GetStringAsync(path));
    Check(gratuityBankHtml.Contains(">Banco</th>") && gratuityBankHtml.Contains(">N.º de cuenta</th>") &&
        gratuityBankHtml.Contains(">CCI</th>"), "Gratificaciones muestra las tres columnas bancarias en listado e impresión");
}
var gratuityFields = ExportFields("GRATIF");
gratuityFields["Frequency"] = "GRATIF";
gratuityFields["From"] = "2026-07-01";
using var gratuityDownload = await PayrollPost(planningUrl + "/Telecredito", gratuityFields, savedGratuityUrl);
var gratuityLines = Encoding.ASCII.GetString(await gratuityDownload.Content.ReadAsByteArrayAsync()).Split("\r\n");
Check(gratuityDownload.IsSuccessStatusCode &&
    gratuityDownload.Content.Headers.ContentDisposition?.FileName?.Contains("_GRATIFICACIONES_") == true &&
    gratuityLines.Length == 3 && gratuityLines[0].Length == 113 && gratuityLines[0][15] == 'G' &&
    gratuityLines[1].Length == 195 && gratuityLines[1][177..194] == "00000000000317.45",
    "Gratificaciones descarga Haberes G por el importe guardado en el semestre");
using var benefitSave = await PayrollPost(planningUrl, new()
{
    ["Frequency"] = "CTS", ["From"] = "2026-05-01",
    ["Lines[0].TrabajadorId"] = "1", ["Lines[0].Base"] = "242.25", ["Lines[0].Incluido"] = "true",
}, savedPlanningUrl);
Check(benefitSave.StatusCode == HttpStatusCode.Redirect, "CTS guarda el importe ingresado");
const string savedBenefitUrl = planningUrl + "?frequency=CTS&from=2026-05-01";
var savedBenefitHtml = await payrollClient.GetStringAsync(savedBenefitUrl);
Check(savedBenefitHtml.Contains("class=\"hyt-table hyt-pay-plan-table\"") &&
    savedBenefitHtml.Contains("19100000000034</td>") && !savedBenefitHtml.Contains(".CuentaCts"),
    "CTS usa la grilla de Planificación y muestra la cuenta del maestro en solo lectura");
var ctsBankPrint = await payrollClient.GetStringAsync(planningUrl + "/Reporte?frequency=CTS&from=2026-05-01");
Check(ctsBankPrint.Contains(">BCP</td>") && ctsBankPrint.Contains(">19100000000034</td>") &&
    ctsBankPrint.Contains(">00219100000000000034</td>"),
    "La impresión CTS muestra el banco, cuenta y CCI de CTS");
Check(savedBenefitHtml.Contains("242.25") && savedBenefitHtml.Contains("enctype=\"multipart/form-data\"") &&
    savedBenefitHtml.Contains("name=\"Attachments\"") && savedBenefitHtml.Contains("name=\"Observation\""),
    "CTS presenta los campos de confirmación y el importe guardado");
foreach (var (frequency, start, minimum, url) in new[]
{
    ("CTS", "2026-05-01", "01/11/2026", savedBenefitUrl),
    ("GRATIF", "2026-07-01", "01/12/2026", savedGratuityUrl)
})
{
    using var rejectedBenefit = await PayrollPost(planningUrl + "/ConfirmarPago", new()
    {
        ["frequency"] = frequency, ["from"] = start, ["Version"] = Convert.ToBase64String(new byte[8]),
        ["Date"] = start, ["Reference"] = "BENEFICIO REINTENTO"
    }, url);
    var rejectedBenefitHtml = WebUtility.HtmlDecode(await payrollClient.GetStringAsync(url));
    Check(rejectedBenefit.StatusCode == HttpStatusCode.Redirect &&
        rejectedBenefitHtml.Contains("id=\"benefit-confirm\" data-hyt-reopen=\"true\"") &&
        rejectedBenefitHtml.Contains($"fecha de pago debe ser a partir del {minimum}") &&
        rejectedBenefitHtml.Contains("BENEFICIO REINTENTO") && rejectedBenefitHtml.Contains(">Pendiente de pago</span>"),
        $"{frequency} conserva el estado pendiente y reabre el formulario con la fecha mínima");
}
var ctsFields = ExportFields("CTS");
ctsFields["Frequency"] = "CTS";
ctsFields["From"] = "2026-05-01";
using var ctsDownload = await PayrollPost(planningUrl + "/Telecredito", ctsFields, savedBenefitUrl);
var ctsLines = Encoding.ASCII.GetString(await ctsDownload.Content.ReadAsByteArrayAsync()).Split("\r\n");
Check(ctsDownload.IsSuccessStatusCode && ctsLines.Length == 3 &&
    ctsLines[0].Length == 125 && ctsLines[0][40..53] == "620655555551 " &&
    ctsLines[1].Length == 193 && ctsLines[1][1..15] == "19100000000034" &&
    ctsLines[0][53..70] == "00000000000242.25" &&
    ctsLines[0][110..125] == (1000152055L + 34).ToString("D15") &&
    ctsLines[1][176..193] == "00000000000242.25",
    "CTS descarga cabecera con RUC y registro con la cuenta CTS y el importe guardados");
var ctsPayment = savingsPayment with { Banco = "BCP", Cuenta = "19100000000034", Cci = "00219100000000000034" };
var ctsBatch = savingsBatch with { Ruc = "20655555551", Abonos = [ctsPayment] };
foreach (var invalidCtsAccount in new string?[] { null, "1910008791097", "19100000000134", "00000000000000" })
{
    var invalidBatch = ctsBatch with { Abonos = [ctsPayment with { Cuenta = invalidCtsAccount }] };
    var invalidCts = Telecredit.Generate(invalidBatch, "CTS", processDay, processDay, "PAGO CTS", false);
    Check(invalidCts.File is null && invalidCts.Errors.Single().Contains("cuenta CTS BCP válida"),
        "CTS rechaza destinos inválidos aunque el trabajador tenga CCI");
}
var missingRucCts = Telecredit.Generate(ctsBatch with { Ruc = null }, "CTS", processDay, processDay, "PAGO CTS", false);
Check(missingRucCts.File is null && missingRucCts.Errors.Single().Contains("RUC"),
    "CTS exige el RUC de la empresa antes de generar el archivo");
using (var paymentContent = new MultipartFormDataContent())
{
    var paymentToken = Regex.Match(savedBenefitHtml, "name=\"__RequestVerificationToken\"[^>]*value=\"([^\"]+)\"");
    var fields = new Dictionary<string, string>
    {
        ["__RequestVerificationToken"] = WebUtility.HtmlDecode(paymentToken.Groups[1].Value),
        ["frequency"] = "CTS", ["from"] = "2026-05-01", ["Version"] = Convert.ToBase64String(new byte[8]),
        ["Date"] = planningToday.ToString("yyyy-MM-dd"), ["Reference"] = "CTS QA", ["Observation"] = "Depósito de prueba"
    };
    foreach (var field in fields)
        paymentContent.Add(new StringContent(field.Value), field.Key);
    paymentContent.Add(new ByteArrayContent("%PDF-1 cargo"u8.ToArray()), "Attachments", "cargo.pdf");
    paymentContent.Add(new ByteArrayContent("%PDF-1 recibo"u8.ToArray()), "Attachments", "recibo.pdf");
    using var confirmation = await payrollClient.PostAsync(planningUrl + "/ConfirmarPago", paymentContent);
    var confirmedHtml = WebUtility.HtmlDecode(await payrollClient.GetStringAsync(savedBenefitUrl));
    Check(confirmation.StatusCode == HttpStatusCode.Redirect && confirmedHtml.Contains("Detalle del pago</h2>") && confirmedHtml.Contains(">Pagada</span>") &&
        confirmedHtml.Contains("Depósito de prueba") &&
        confirmedHtml.Contains("cargo.pdf") && confirmedHtml.Contains("recibo.pdf"),
        "Confirmar CTS conserva la observación y ambos adjuntos");
    Check(payrollR2.Files.Keys.Count(key => Regex.IsMatch(key, "^PagoCTS/1/[a-f0-9]{32}[.]pdf$")) == 2,
        "La confirmación guarda ambos documentos en objetos R2 privados dentro de PagoCTS/1");
    var document = await payrollClient.GetByteArrayAsync(planningUrl + "/DocumentoPago?frequency=CTS&from=2026-05-01&index=1");
    Check(document.AsSpan().SequenceEqual("%PDF-1 recibo"u8), "Descarga protegida devuelve el segundo adjunto de CTS");
    var benefitsReport = WebUtility.HtmlDecode(await payrollClient.GetStringAsync("/Planillas/Reportes?kind=CTS&year=2026&period=2&status=PAGADA"));
    Check(benefitsReport.Contains("Ver 2 adjuntos") && benefitsReport.Contains("CTS QA") && benefitsReport.Contains("242.25"),
        "El reporte CTS recupera el correlativo, el importe y los adjuntos del período pagado");
}
await VerifyPaymentAttachmentActions(savedBenefitUrl, "CTS");
await VerifyPaymentAttachmentActions("/Planillas/Reportes?kind=CTS&year=2026&period=2&status=PAGADA", "Reporte de CTS");
var storedAttachments = (await workerRepository.PlanAsync("prueba","CTS",new DateOnly(2026,5,1),default)).AdjuntosPago;
foreach (var (frequency, from, report, name) in new[]
{
    ("GRATIF",new DateOnly(2026,7,1),"/Planillas/Reportes?kind=GRATIF&year=2026&period=2&status=PAGADA","Gratificaciones"),
    ("SEMANAL",new DateOnly(2026,11,9),"/Planillas/Reportes?kind=PLANILLA&month=2026-11&status=PAGADA","Planificación")
})
{
    await workerRepository.SavePlanAsync("prueba",frequency,from,null,[new() { TrabajadorId=1, Base=350m, Incluido=true }],default);
    await workerRepository.ConfirmPlanAsync("prueba",frequency,from,new byte[8],from,"Prueba",default,new(null,storedAttachments!));
    await VerifyPaymentAttachmentActions(planningUrl+$"?frequency={frequency}&from={from:yyyy-MM-dd}",name);
    await VerifyPaymentAttachmentActions(report,"Reporte de "+name);
}
Check(workerHtml.Contains("/Planillas/Trabajadores/1/Vacaciones") && !workerHtml.Contains("Registro horario"),
    "La ficha del trabajador enlaza a vacaciones y retira el acceso de registro horario");
Check((await payrollClient.GetStringAsync("/Planillas/Trabajadores")).Contains("Vacaciones pendientes"),
    "El listado muestra la columna de vacaciones pendientes");
const string vacationsUrl = "/Planillas/Trabajadores/1/Vacaciones";
var vacationHtml = await payrollClient.GetStringAsync(vacationsUrl);
Check(vacationHtml.Contains("Vacaciones pendientes") && vacationHtml.Contains("Registrar vacaciones") &&
    vacationHtml.Contains("Registrar salida de vacaciones"), "Vacaciones presenta saldo y tarjetas separadas");
Check((await PayrollPost(vacationsUrl + "/Periodos", new()
{
    ["From"] = "2025-01-01", ["To"] = "2025-12-31", ["Days"] = "10"
}, vacationsUrl)).StatusCode == HttpStatusCode.Redirect, "Registro de período de vacaciones por formulario MVC");
Check((await PayrollPost(vacationsUrl, new()
{
    ["PeriodId"] = "1", ["From"] = "2026-11-12", ["To"] = "2026-11-13", ["Days"] = "2", ["Status"] = "APROBADA"
})).StatusCode == HttpStatusCode.Redirect && (await payrollClient.GetStringAsync(vacationsUrl)).Contains("APROBADA"),
    "Las vacaciones registradas aparecen en el historial MVC");
// Firma: FRANCO LARA - 04/12/2026 | Cobertura MVC de la programación de vacaciones y del selector de terceros situado junto al nombre en comprobantes.
const string scheduleUrl = "/Planillas/Trabajadores/1/ProgramacionVacaciones";
var scheduleWorkers = WebUtility.HtmlDecode(await payrollClient.GetStringAsync("/Planillas/Trabajadores"));
Check(scheduleWorkers.Contains("Vacaciones programadas") && scheduleWorkers.Contains("hyt-schedule-empty") &&
    scheduleWorkers.Contains("Sin programar") && scheduleWorkers.Contains(scheduleUrl),
    "El listado muestra la burbuja de vacaciones sin periodos con estilo distinto");
Check(WebUtility.HtmlDecode(await payrollClient.GetStringAsync("/Planillas/Trabajadores/Ficha/1")).Contains(scheduleUrl),
    "La ficha del trabajador enlaza a la programación de vacaciones");
Check(WebUtility.HtmlDecode(await payrollClient.GetStringAsync(scheduleUrl)).Contains("Programar período"), "La programación ofrece el registro de periodos");
Check((await PayrollPost(scheduleUrl, new() { ["From"] = "2027-02-10", ["To"] = "2027-02-01", ["Note"] = "Fechas invertidas" }))
    .StatusCode == HttpStatusCode.Redirect && WebUtility.HtmlDecode(await payrollClient.GetStringAsync(scheduleUrl)).Contains("La fecha de fin no puede ser anterior"),
    "La programación rechaza una fecha de fin anterior a la de inicio");
Check((await PayrollPost(scheduleUrl, new() { ["From"] = "2027-02-01", ["To"] = "2027-02-15", ["Note"] = "Primer tramo" }))
    .StatusCode == HttpStatusCode.Redirect && (await PayrollPost(scheduleUrl, new() { ["From"] = "2027-08-01", ["To"] = "2027-08-15" }, scheduleUrl))
    .StatusCode == HttpStatusCode.Redirect, "Registro de varios periodos de vacaciones programados");
var scheduleHtml = WebUtility.HtmlDecode(await payrollClient.GetStringAsync(scheduleUrl));
Check(scheduleHtml.Contains("01/02/2027") && scheduleHtml.Contains("15/08/2027") && scheduleHtml.Contains("Primer tramo") &&
    scheduleHtml.Contains("<td>15</td>") && scheduleHtml.Contains("30</strong> días programados"),
    "La programación lista los periodos con sus días calendario y el total");
Check((await PayrollPost(scheduleUrl, new() { ["ScheduleId"] = "1", ["Version"] = Convert.ToBase64String(new byte[8]),
    ["From"] = "2027-02-01", ["To"] = "2027-02-20", ["Note"] = "Primer tramo ampliado" }, scheduleUrl + "?scheduleId=1"))
    .StatusCode == HttpStatusCode.Redirect && WebUtility.HtmlDecode(await payrollClient.GetStringAsync(scheduleUrl)).Contains("Primer tramo ampliado"),
    "Edición de un período programado");
var schedulePopup = WebUtility.HtmlDecode(await payrollClient.GetStringAsync(scheduleUrl + "?popup=true"));
Check(schedulePopup.Contains("data-document-title=\"Programación de vacaciones") && schedulePopup.Contains("20/02/2027") &&
    !schedulePopup.Contains("<html"), "La burbuja abre la programación en pop-up");
Check(WebUtility.HtmlDecode(await payrollClient.GetStringAsync("/Planillas/Trabajadores")).Contains("2 períodos"), "La burbuja muestra el contador de periodos");
Check((await PayrollPost(scheduleUrl + "/Anular", new() { ["scheduleId"] = "2", ["version"] = Convert.ToBase64String(new byte[8]), ["reason"] = "Cambio de turno" },
    scheduleUrl + "?cancelId=2")).StatusCode == HttpStatusCode.Redirect &&
    WebUtility.HtmlDecode(await payrollClient.GetStringAsync(scheduleUrl)) is var cancelledHtml &&
    cancelledHtml.Contains("hyt-schedule-cancelled") && cancelledHtml.Contains("Motivo de anulación: Cambio de turno"),
    "Anulación de un período programado con motivo, conservando el registro");
var takeHtml = WebUtility.HtmlDecode(await payrollClient.GetStringAsync(scheduleUrl + "?takeId=1"));
Check(takeHtml.Contains("Marcar como tomada") && takeHtml.Contains("name=\"periodId\""), "Marcar como tomada pide el período de días reconocidos");
Check((await PayrollPost(scheduleUrl + "/Tomar", new() { ["scheduleId"] = "1", ["version"] = Convert.ToBase64String(new byte[8]), ["periodId"] = "1" },
    scheduleUrl + "?takeId=1")).StatusCode == HttpStatusCode.Redirect &&
    WebUtility.HtmlDecode(await payrollClient.GetStringAsync(scheduleUrl)) is var takenHtml && takenHtml.Contains("<td>Tomada</td>") &&
    !takenHtml.Contains("takeId=1") && takenHtml.Contains("20 días ya tomados"),
    "Marcar como tomada cambia el estado y retira las acciones del período");
Check(WebUtility.HtmlDecode(await payrollClient.GetStringAsync("/Planillas/Trabajadores")).Contains("Sin programar") &&
    (await payrollClient.GetAsync(scheduleUrl + "?scheduleId=1")).StatusCode == HttpStatusCode.NotFound,
    "Los periodos tomados o anulados no cuentan en la burbuja ni se editan");
const string attendanceUrl = "/Planillas/Trabajadores/1/Asistencia";
Check((await PayrollPost(attendanceUrl, new()
{
    ["Entry"] = "2026-11-09T08:00", ["Exit"] = "2026-11-09T17:00", ["ExtraMinutes"] = "60"
})).StatusCode == HttpStatusCode.Redirect &&
    (await payrollClient.GetStringAsync(attendanceUrl + "?from=2026-11-01&to=2026-11-30")).Contains("17:00"),
    "La jornada registrada muestra la salida y el total de extras");

// Firma: FRANCO LARA - 10/11/2026 | Cobertura MVC de provisiones y emisión.
payrollAccess.Account=payrollAccess.Account with {Permissions=["FACTURADO.CONSULTAR","FACTURADO.EDITAR","PAGOS_PROVEEDOR.CONSULTAR","PAGOS_PROVEEDOR.EDITAR","COSTOS_PROVEEDOR.CONSULTAR","COSTOS_PROVEEDOR.EDITAR","PRESUPUESTOS.CONSULTAR"]};
foreach(var scope in new[]{"compras","ventas"})
{
    var listing=await payrollClient.GetStringAsync("/Comprobantes/"+scope);
    Check(listing.Contains("Nuevo registro")&&listing.Contains("name=\"tipo\""),"Listado de comprobantes con filtro por tipo: "+scope);
    var newHtml=await payrollClient.GetStringAsync("/Comprobantes/"+scope+"/Nuevo");
    Check(newHtml.Contains("multipart/form-data")&&newHtml.Contains("Input.Detalle[0].Descripcion")&&newHtml.Contains("name=\"Input.Fecha\""),"Registro manual y XML disponibles: "+scope);
    Check(newHtml.Contains("multiple")&&newHtml.Contains("commercial-party-lookup")&&newHtml.Contains("data-commercial-lines-total")&&newHtml.Contains("data-commercial-tax")&&newHtml.Contains("data-commercial-total"),
        "La ficha ofrece carga múltiple, ventana de ayuda y tarjeta de totales: "+scope);
    Check(scope == "compras"
        ? newHtml.Contains("data-catalog-select=\"022\"") && newHtml.Contains("Input.MonedaDetraccion") &&
            newHtml.Contains("commercial-withholding-amount") && newHtml.Contains("commercial-withholding-equivalent")
        : newHtml.Contains("commercial-withholding-lookup") && newHtml.Contains("Input.CodigoDetraccion") &&
            newHtml.Contains("commercial-withholding-rate") && newHtml.Contains("data-commercial-withholding-url") &&
            listing.Contains("Afecto a detracción") && listing.Contains("Saldo pendiente") && !newHtml.Contains("Input.MonedaDetraccion"),
        "El registro muestra los controles de detracción según el tipo de comprobante: "+scope);
    var detailsHtml=await payrollClient.GetStringAsync("/Comprobantes/"+scope+"/1");
    Check(detailsHtml.Contains("Producto de prueba")&&detailsHtml.Contains("commercial-totals"),
        "Consulta de comprobante muestra partidas y tarjeta de totales: "+scope);
    var printHtml=await payrollClient.GetStringAsync("/Comprobantes/"+scope+"/1?print=true");
    Check(printHtml.Contains("data-report-csv")&&!printHtml.Contains("data-commercial-form"),"Impresión y CSV del comprobante: "+scope);
}
foreach(var deleteScope in new[]{"compras","ventas"})
{
    var deleteHtml=await payrollClient.GetStringAsync("/Comprobantes/"+deleteScope+"/1/Eliminar");
    Check(deleteHtml.Contains("Confirmar eliminación")&&deleteHtml.Contains("0x0000000000000001"),
        "Eliminar abre confirmación con versión en "+deleteScope);
    var deleteToken=Regex.Match(deleteHtml,"name=\"__RequestVerificationToken\"[^>]+value=\"([^\"]+)\"").Groups[1].Value;
    var deletedResponse=await payrollClient.PostAsync("/Comprobantes/"+deleteScope+"/1/Eliminar",new FormUrlEncodedContent(new Dictionary<string,string>{
        ["__RequestVerificationToken"]=deleteToken,["version"]="0x0000000000000001"
    }));
    Check(deletedResponse.StatusCode==HttpStatusCode.Redirect&&payrollFactory.Commercial.DeletedId==1,
        "La confirmación elimina el ID solicitado en "+deleteScope);
}
payrollFactory.Commercial.DeletionBlocked=true;
foreach(var blockedScope in new[]{"compras","ventas"})
{
    var blockedList=await payrollClient.GetStringAsync("/Comprobantes/"+blockedScope);
    var blockedDelete=await payrollClient.GetStringAsync("/Comprobantes/"+blockedScope+"/1/Eliminar");
    Check(blockedList.Contains("aria-disabled=\"true\" title=\"Tiene pagos registrados.") &&
        !blockedDelete.Contains("Confirmar eliminación") && blockedDelete.Contains("Tiene pagos registrados."),
        "El listado y la confirmación bloquean eliminar con pagos en "+blockedScope);
}
payrollFactory.Commercial.DeletionBlocked=false;
var purchasesForConsult = await payrollClient.GetStringAsync("/Comprobantes/compras");
var purchaseConsult = ConsultLink(purchasesForConsult);
Check(purchaseConsult == "/Comprobantes/compras/1/Editar" && !Regex.IsMatch(purchasesForConsult, ">(Ver|Editar)</a>"),
    "Registro de compras ofrece un solo Consultar que abre en edición");
var purchaseEditor = payrollAccess.Account;
payrollAccess.Account = purchaseEditor with { Permissions = ["PAGOS_PROVEEDOR.CONSULTAR"] };
Check(ConsultLink(await payrollClient.GetStringAsync("/Comprobantes/compras")) == "/Comprobantes/compras/1",
    "Registro de compras dirige Consultar a solo lectura sin permiso de edición");
payrollAccess.Account = purchaseEditor;
var purchaseEditHtml = await payrollClient.GetStringAsync(purchaseConsult);
Check(purchaseEditHtml.Contains("Guardar cambios") && purchaseEditHtml.Contains("Producto de prueba") &&
    purchaseEditHtml.Contains("name=\"Input.Serie\"") && !purchaseEditHtml.Contains("data-commercial-series"),
    "Editar compras conserva serie libre y carga datos y partidas");
var purchaseEditToken = Regex.Match(purchaseEditHtml, "name=\"__RequestVerificationToken\"[^>]+value=\"([^\"]+)\"").Groups[1].Value;
var purchaseEditFields = new Dictionary<string,string>{
    ["__RequestVerificationToken"]=purchaseEditToken,["Input.VersionEdicion"]="0x0000000000000001",
    ["Input.Fecha"]="2026-11-10",["Input.FechaVencimientoEdicion"]="2026-12-20",["Input.Tipo"]="01",
    ["Input.Serie"]="F999",["Input.Numero"]="123",["Input.Moneda"]="PEN",["Input.FormaPago"]="Crédito",
    ["Input.DocumentoTercero"]="20600000001",["Input.NombreTercero"]="Proveedor corregido",
    ["Input.Detalle[0].Descripcion"]="Compra corregida",["Input.Detalle[0].Unidad"]="UND",
    ["Input.Detalle[0].Cantidad"]="1",["Input.Detalle[0].Precio"]="100"
};
var purchaseEdited=await payrollClient.PostAsync("/Comprobantes/compras/1/Editar",new FormUrlEncodedContent(purchaseEditFields));
Check(purchaseEdited.StatusCode==HttpStatusCode.Redirect && payrollFactory.Commercial.SavedDocumentId==1 &&
    payrollFactory.Commercial.Saved?.Serie=="F999","Guardar compra edita el mismo registro con la serie del proveedor");
var preSeriesPermissions=payrollAccess.Account.Permissions;
payrollAccess.Account=payrollAccess.Account with {Permissions=[..preSeriesPermissions,"CONFIGURACION.CONSULTAR","CONFIGURACION.EDITAR"]};
var electronicSettings = await payrollClient.GetStringAsync("/Configuracion/HYT/ComprobantesElectronicos");
var seriesToken = Regex.Match(electronicSettings, "name=\"__RequestVerificationToken\"[^>]+value=\"([^\"]+)\"").Groups[1].Value;
var seriesSaved = await payrollClient.PostAsync("/Configuracion/HYT/ComprobantesElectronicos",new FormUrlEncodedContent(new Dictionary<string,string>{
    ["__RequestVerificationToken"]=seriesToken,["tipo"]="01",["serie"]="F900"
}));
Check(seriesSaved.StatusCode==HttpStatusCode.Redirect &&
    (await payrollClient.GetStringAsync("/Configuracion/HYT/ComprobantesElectronicos")).Contains("F900"),
    "Configuración permite agregar y consultar una serie de factura");
payrollAccess.Account=payrollAccess.Account with {Permissions=preSeriesPermissions};
var salesListingForEdit = await payrollClient.GetStringAsync("/Comprobantes/ventas");
var saleConsult = ConsultLink(salesListingForEdit);
Check(saleConsult == "/Comprobantes/ventas/1/Editar" && !Regex.IsMatch(salesListingForEdit, ">(Ver|Editar)</a>"),
    "Emisión de comprobantes usa Consultar para abrir en edición");
var saleEditor = payrollAccess.Account;
payrollAccess.Account = saleEditor with { Permissions = ["FACTURADO.CONSULTAR"] };
Check(ConsultLink(await payrollClient.GetStringAsync("/Comprobantes/ventas")) == "/Comprobantes/ventas/1",
    "Emisión de comprobantes dirige Consultar a solo lectura sin permiso de edición");
payrollAccess.Account = saleEditor;
var editSale = await payrollClient.GetStringAsync(saleConsult);
Check(editSale.Contains("Editar comprobante") && editSale.Contains("Producto de prueba") &&
    editSale.Contains("0x0000000000000001") && editSale.Contains("Guardar cambios"),"Editar carga datos, partidas y versión del comprobante");
var editSaleToken=Regex.Match(editSale, "name=\"__RequestVerificationToken\"[^>]+value=\"([^\"]+)\"").Groups[1].Value;
var editFields=new Dictionary<string,string>{
    ["__RequestVerificationToken"]=editSaleToken,["clienteId"]="1",["Input.VersionEdicion"]="0x0000000000000001",
    ["Input.Fecha"]="2026-11-10",["Input.FechaVencimientoEdicion"]="2026-12-12",["Input.Tipo"]="01",["Input.Serie"]="F001",
    ["Input.Numero"]="123",["Input.Moneda"]="PEN",["Input.FormaPago"]="Crédito",["Input.DocumentoTercero"]="20600000001",
    ["Input.NombreTercero"]="Tercero de prueba",["Input.Detalle[0].Descripcion"]="Partida corregida",
    ["Input.Detalle[0].Unidad"]="NIU",["Input.Detalle[0].Cantidad"]="1",["Input.Detalle[0].Precio"]="100"
};
var editedSale=await payrollClient.PostAsync("/Comprobantes/ventas/1/Editar",new FormUrlEncodedContent(editFields));
Check(editedSale.StatusCode==HttpStatusCode.Redirect && payrollFactory.Commercial.SavedDocumentId==1 &&
    payrollFactory.Commercial.Saved?.Detalle.Single().Descripcion=="Partida corregida",
    "Guardar cambios actualiza el mismo ID de venta con sus partidas editadas");
var salesForm = await payrollClient.GetStringAsync("/Comprobantes/ventas/Nuevo?clienteId=1");
var salesBudgetOptions = await payrollClient.GetStringAsync("/Comprobantes/ventas/Presupuestos?clienteId=1&buscar=202611000002");
Check(salesForm.Contains("data-commercial-budget-open") && salesForm.Contains("commercial-budget-lookup") &&
    !salesForm.Contains("<select id=\"commercial-presupuestoId\"") &&
    salesBudgetOptions.Contains("202611000002"),
    "La precarga de ventas abre la ayuda de presupuestos del cliente");
Check(salesForm.Contains("data-commercial-series") && salesForm.Contains("data-series-type=\"01\"") &&
    salesForm.Contains("F002") && salesForm.Contains("B001"),"Ventas ofrece varias series y su tipo para filtrar el combo");
var saleWithBudget = await payrollClient.GetStringAsync("/Comprobantes/ventas/Nuevo?clienteId=1&presupuestoId=2");
Check(saleWithBudget.Contains("name=\"Input.OrdenCompraId\" value=\"1\"") &&
    saleWithBudget.Contains("id=\"commercial-order-number\" value=\"OC-QA\""),
    "Elegir un presupuesto de venta precarga la OC vinculada y muestra su número");
foreach(var linkScope in new[]{"compras","ventas"})
{
    var listing=await payrollClient.GetStringAsync("/Comprobantes/"+linkScope);
    Check(listing.Contains(linkScope=="compras"?"Vincular trabajos":"Vincular presupuestos"),"El listado ofrece vinculación: "+linkScope);
    var linkUrl="/Comprobantes/"+linkScope+"/1/Vincular?popup=true";
    var linkHtml=await payrollClient.GetStringAsync(linkUrl);
    Check(!linkHtml.Contains("<html")&&linkHtml.Contains("name=\"ids\""),"La vinculación abre como diálogo parcial: "+linkScope);
    if (linkScope == "compras")
    {
        var workMatches = await payrollClient.GetStringAsync("/Comprobantes/compras/1/TrabajosDisponibles?buscar=202611000003");
        Check(linkHtml.Contains("data-cost-options-query") && !workMatches.Contains("<html") &&
            workMatches.Contains("Trabajo dos") && !workMatches.Contains("Trabajo uno"),
            "El pop-up consulta trabajos disponibles por presupuesto y recibe solo las filas del resultado");
    }
    var response=await PayrollPost("/Comprobantes/"+linkScope+"/1/Vincular",new()
    {["popup"]="true",["ids[0]"]="2",["ids[1]"]="3",["retorno"]="/Comprobantes/"+linkScope+"?pagina=2"},linkUrl);
    Check(response.StatusCode==HttpStatusCode.OK&&payrollFactory.Commercial.LinkedIds.Count==2&&
        (await response.Content.ReadAsStringAsync()).Contains("pagina=2"),"La vinculación conserva selección múltiple y filtros: "+linkScope);
}
var orderLookupHtml = await payrollClient.GetStringAsync("/Comprobantes/ventas/Nuevo?clienteId=1");
Check(orderLookupHtml.Contains("Input.OrdenCompraId") && orderLookupHtml.Contains("commercial-order-lookup") &&
    orderLookupHtml.Contains("OrdenesCompra?clienteId=1"), "El registro de ventas ofrece el pop-up de órdenes del cliente");
var customerOrders = await payrollClient.GetStringAsync("/Comprobantes/ventas/OrdenesCompra?clienteId=1&buscar=CONF-QA");
Check(customerOrders.Contains("OC-QA") && customerOrders.Contains("CONF-QA"),
    "La ayuda de órdenes devuelve el número de confirmación junto a la orden");
var linkOrderResponse = await PayrollPost("/Comprobantes/ventas/1/OrdenCompra", new()
{
    ["ordenCompraId"] = "1"
}, "/Comprobantes/ventas/1");
Check(linkOrderResponse.StatusCode == HttpStatusCode.Redirect && payrollFactory.Commercial.LinkedOrderId == 1,
    "Una venta registrada puede asociar su orden desde la ficha");
const string withholdingUrl="/Administracion/Detracciones";
var originalWithholdingPermissions = payrollAccess.Account.Permissions;
payrollAccess.Account = payrollAccess.Account with { Permissions = [.. originalWithholdingPermissions, "PROVEEDORES.CUENTA", "REPORTES.IMPRIMIR"] };
var withholdingList=await payrollClient.GetStringAsync(withholdingUrl);
Check(withholdingList.Contains("Registrar pago") && withholdingList.Contains("name=\"estado\"") &&
    ConsultLink(withholdingList) == "/Comprobantes/compras/1",
    "Pago de detracciones permite consultar el comprobante y conserva el pago en diálogo");
Check(withholdingList.Contains("00012345678") &&
    (await payrollClient.GetStringAsync(withholdingUrl + "?print=true")).Contains("00012345678"),
    "Pago de detracciones muestra la cuenta del Banco de la Nación al listar e imprimir");
var withholdingBankPermissions = payrollAccess.Account.Permissions;
payrollAccess.Account = payrollAccess.Account with { Permissions = withholdingBankPermissions.Where(permission => permission != "PROVEEDORES.CUENTA").ToArray() };
Check(!(await payrollClient.GetStringAsync(withholdingUrl)).Contains("00012345678") &&
    !(await payrollClient.GetStringAsync(withholdingUrl + "?print=true")).Contains("00012345678"),
    "Pago de detracciones protege la cuenta en listado e impresión sin permiso");
payrollAccess.Account = payrollAccess.Account with { Permissions = originalWithholdingPermissions };
var withholdingPaymentUrl=withholdingUrl+"/1/Pagar?popup=true";
var withholdingPaid=await PayrollPost(withholdingUrl+"/1/Pagar",new()
{["fecha"]="2026-11-10",["importe"]="12",["operacion"]="CONST-009",["retorno"]=withholdingUrl+"?estado=PENDIENTE"},withholdingPaymentUrl);
Check(withholdingPaid.StatusCode==HttpStatusCode.OK&&(await withholdingPaid.Content.ReadAsStringAsync()).Contains("redirect"),
    "El pago de detracción se registra desde el listado y devuelve su destino");
var commercialSaved=await PayrollPost("/Comprobantes/compras/Guardar",new()
{
    ["Input.Tipo"]="01",["Input.Serie"]="F001",["Input.Numero"]="999",["Input.Fecha"]="2026-11-10",["Input.FechaVencimiento"]="2026-12-11",
    ["Input.Moneda"]="PEN",["Input.MonedaDetraccion"]="PEN",["Input.DocumentoTercero"]="20600000001",
    ["Input.NombreTercero"]="Proveedor de prueba",["Input.FormaPago"]="Crédito",["Input.PlazoPagoDias"]="30",["Input.Importe"]="999",
    ["Input.Detalle[0].Descripcion"]="Producto",["Input.Detalle[0].Unidad"]="NIU",["Input.Detalle[0].Cantidad"]="1",
    ["Input.Detalle[0].Precio"]="100",["Input.Detalle[0].Importe"]="999"
},"/Comprobantes/compras/Nuevo");
Check(commercialSaved.StatusCode==HttpStatusCode.Redirect&&payrollFactory.Commercial.Saved is { Importe:118m } savedCommercial && savedCommercial.Detalle.Single().Importe==100m && savedCommercial.FechaVencimiento==new DateOnly(2026,12,10),
    "Compras calcula partidas, IGV, total y vencimiento de crédito aunque se envíen otros valores");
var purchaseForm = await payrollClient.GetStringAsync("/Comprobantes/compras/Nuevo");
var supplierName = purchaseForm.IndexOf("name=\"Input.NombreTercero\"", StringComparison.Ordinal);
var supplierDocument = purchaseForm.IndexOf("name=\"Input.DocumentoTercero\"", StringComparison.Ordinal);
var supplierLookup = purchaseForm.IndexOf("data-commercial-party-open", StringComparison.Ordinal);
Check(supplierName >= 0 && supplierName < supplierLookup && supplierLookup < supplierDocument &&
    purchaseForm.Contains("data-commercial-payment") && purchaseForm.Contains("value=\"120\"") &&
    purchaseForm.Contains("data-commercial-item-number"),
    "Compras empieza con el proveedor y usa el mismo plazo y detalle que ventas");

const string newSaleUrl = "/Comprobantes/ventas/Nuevo?clienteId=1";
var saleForm = await payrollClient.GetStringAsync(newSaleUrl);
var invoiceLookup = await payrollClient.GetStringAsync("/Comprobantes/ventas/FacturasEmitidas?clienteId=1&buscar=F001");
Check(saleForm.Contains("data-credit-invoice-search") && saleForm.Contains("name=\"Input.CodigoMotivoNota\"") &&
    saleForm.Contains("list=\"commercial-units\"") && invoiceLookup.Contains("F001-123"),
    "La nota de crédito usa la ayuda de facturas del cliente y los catálogos SUNAT");
Check((await payrollClient.GetAsync("/Comprobantes/ventas/FacturasEmitidas?clienteId=1&desde=2026-11-11&hasta=2026-11-10")).StatusCode == HttpStatusCode.BadRequest,
    "La ayuda de facturas rechaza un rango de fechas invertido");
var clientName = saleForm.IndexOf("name=\"Input.NombreTercero\"", StringComparison.Ordinal);
var clientDocument = saleForm.IndexOf("name=\"Input.DocumentoTercero\"", StringComparison.Ordinal);
var clientLookup = saleForm.IndexOf("data-commercial-party-open", StringComparison.Ordinal);
Check(clientName >= 0 && clientName < clientLookup && clientLookup < clientDocument &&
    saleForm.Contains("data-commercial-payment") && saleForm.Contains("value=\"120\""),
    "El registro de ventas empieza con el cliente y ofrece los plazos de crédito");
var saleFields = new Dictionary<string, string>
{
    ["clienteId"] = "1", ["Input.Tipo"] = "01", ["Input.Fecha"] = "2026-12-20",
    ["Input.DocumentoTercero"] = "20600000001", ["Input.NombreTercero"] = "Tercero de prueba",
    ["Input.Detalle[0].Descripcion"] = "Producto", ["Input.Detalle[0].Unidad"] = "NIU",
    ["Input.Detalle[0].Cantidad"] = "1", ["Input.Detalle[0].Precio"] = "100",
    ["Input.FechaVencimiento"] = "2026-12-21", ["Input.FormaPago"] = "Crédito", ["Input.PlazoPagoDias"] = "30"
};
var creditSale = await PayrollPost("/Comprobantes/ventas/Guardar", saleFields, newSaleUrl);
Check(creditSale.StatusCode == HttpStatusCode.Redirect &&
    payrollFactory.Commercial.Saved?.FechaVencimiento == new DateOnly(2027, 1, 19),
    "Ventas calcula el vencimiento de crédito en el servidor aunque se envíe otra fecha");
saleFields["Input.PlazoPagoDias"] = "20";
var invalidCredit = await PayrollPost("/Comprobantes/ventas/Guardar", saleFields, newSaleUrl);
Check(invalidCredit.StatusCode == HttpStatusCode.OK && (await invalidCredit.Content.ReadAsStringAsync()).Contains("permita calcular"),
    "Ventas rechaza plazos fuera del selector");
saleFields["Input.FormaPago"] = "Contado";
saleFields.Remove("Input.PlazoPagoDias");
var cashSale = await PayrollPost("/Comprobantes/ventas/Guardar", saleFields, newSaleUrl);
Check(cashSale.StatusCode == HttpStatusCode.Redirect &&
    payrollFactory.Commercial.Saved?.FechaVencimiento == new DateOnly(2026, 12, 20),
    "Ventas al contado vence en la fecha de emisión");

saleFields["Input.Serie"] = "F001";
saleFields["Input.Numero"] = "999";
saleFields["Input.Detalle[0].Cantidad"] = "1.5";
foreach (var scope in new[] { "compras", "ventas" })
{
    var fractionalQuantity = await PayrollPost($"/Comprobantes/{scope}/Guardar", saleFields,
        $"/Comprobantes/{scope}/Nuevo?clienteId=1");
    Check(fractionalQuantity.StatusCode == HttpStatusCode.OK &&
        (await fractionalQuantity.Content.ReadAsStringAsync()).Contains("entero."),
        $"El registro manual rechaza cantidades fraccionarias: {scope}");
}

payrollAccess.Account=payrollAccess.Account with {Permissions=["PAGOS_PROVEEDOR.CONSULTAR"]};
Check(!(await payrollClient.GetStringAsync("/Comprobantes/compras")).Contains("Nuevo registro")&&
    (await payrollClient.GetAsync("/Comprobantes/ventas")).StatusCode==HttpStatusCode.Redirect,"Consulta restringida respeta permisos de compras y ventas");

var purchasesFactoring = await payrollClient.GetStringAsync("/Comprobantes/compras?factoring=true");
Check(payrollFactory.Commercial.HasFactoring is null && !purchasesFactoring.Contains("commercial-factoring"),
    "Factoring se filtra solo en Emisión de comprobantes");

payrollAccess.Account=payrollAccess.Account with {Permissions=["FACTORING.CONSULTAR","FACTORING.EDITAR","FACTURADO.CONSULTAR"]};
const string factoringUrl="/Administracion/Factoring";
Check((await payrollClient.GetStringAsync(factoringUrl)).Contains("Nuevo lote"),"Administración muestra el listado de Factoring");
var factoringListing = await payrollClient.GetStringAsync(factoringUrl + "?buscar=prueba-reporte&estado=ACEPTADO");
Check(ConsultLink(factoringListing) == factoringUrl + "/8" && !factoringListing.Contains(">Ver</a>") &&
    factoringListing.Contains(factoringUrl + "/8?print=true"),
    "Factoring usa Consultar y conserva la impresión por lote");
var factoringForm=await payrollClient.GetStringAsync(factoringUrl+"/Nuevo");
Check(factoringForm.Contains("Input.Facturas") && factoringForm.Contains("data-hyt-open=\"factoring-bank-lookup\"") &&
    factoringForm.Contains("data-catalog-select=\"Financiera de prueba\""),"La ficha de factoring ofrece la ayuda de financieras en un diálogo");
var factoringSave=await PayrollPost(factoringUrl+"/Guardar",new()
{
    ["Input.Financiera"]="Financiera de prueba",["Input.FechaNegociacion"]="2026-11-10",
    ["Input.Porcentaje"]="3.125",["Input.Facturas"]="1"
},factoringUrl+"/Nuevo");
Check(factoringSave.StatusCode==HttpStatusCode.Redirect&&payrollFactory.Commercial.SavedFactoring?.Porcentaje==3.125m,
    "El registro de factoring conserva el porcentaje y la selección");
var factoringPrint=await payrollClient.GetStringAsync(factoringUrl+"/1?print=true");
Check(factoringPrint.Contains("Financiera de prueba")&&factoringPrint.Contains("F001-123")&&factoringPrint.Contains("data-report-csv"),
    "El lote tiene reporte HTML con sus facturas e impresión y CSV");
var reportWithoutChanges = await payrollClient.GetStringAsync(factoringUrl + "/1");
Check(reportWithoutChanges.Contains("""<p class="hyt-success-notice" role="status">Lote de factoring guardado.</p>"""),
    "Guardar el factoring muestra la confirmación verde en la ficha");
Check(reportWithoutChanges.Contains("Aceptar lote") && !reportWithoutChanges.Contains("Cerrar lote"),
    "Un lote registrado ofrece aceptar");
Check((await PayrollPost(factoringUrl + "/1/Estado", new() { ["estado"] = "ACEPTADO" }, factoringUrl + "/1")).StatusCode == HttpStatusCode.Redirect &&
    (await payrollClient.GetStringAsync(factoringUrl + "/1")).Contains("Cerrar lote"), "El lote aceptado ofrece cerrar");
Check((await PayrollPost(factoringUrl + "/1/Estado", new() { ["estado"] = "CERRADO" }, factoringUrl + "/1")).StatusCode == HttpStatusCode.Redirect &&
    (await payrollClient.GetStringAsync(factoringUrl + "/1?print=true")).Contains("Cerrado"), "La impresión muestra el lote cerrado");
const string collectionsUrl = "/Administracion/Cobranza";
Check((await payrollClient.GetAsync(collectionsUrl)).StatusCode == HttpStatusCode.Redirect,
    "Cobranza exige permiso propio");
payrollAccess.Account = payrollAccess.Account with { Permissions = [.. payrollAccess.Account.Permissions,
    "COBRANZA.CONSULTAR", "COBRANZA.EDITAR", "REPORTES.IMPRIMIR"] };
var collectionMap = await payrollClient.GetStringAsync("/MapaOperativo");
var operationDiagram = await payrollClient.GetStringAsync("/MapaOperativo/Diagrama/operacion");
Check(collectionMap.Contains("data-module=\"cobranza\"") &&
    operationDiagram.Contains("data-node-id=\"cobranza\"") &&
    operationDiagram.Contains("data-edge-from=\"factoring\" data-edge-to=\"cobranza\""),
    "El mapa operativo enlaza Cobranza y muestra su relacion con Factoring");
Check(operationDiagram.Contains("data-node-id=\"utilitario\"") &&
    Regex.IsMatch(collectionMap, "data-module=\"unir-pdf\"[^>]*href=\"/Utilitario/UnirPdf\"[^>]*>Unir PDF</a>"),
    "El nodo Utilitario del mapa de Operación enlaza a Unir PDF");
Check((await payrollClient.GetAsync("/modulo/cobranza")).Headers.Location?.OriginalString == collectionsUrl,
    "El acceso Cobranza del mapa dirige al modulo autorizado");
var collectionList = await payrollClient.GetStringAsync(collectionsUrl);
Check(collectionList.Contains("Cobrar seleccionadas") && collectionList.Contains("Medio de pago") &&
    collectionList.Contains("F001-1") && ConsultLink(collectionList) == collectionsUrl + "/1" &&
    !collectionList.Contains(">Ver</a>") && collectionList.Contains("Registrar cobro"),
    "Cobranza usa Consultar y conserva el cobro individual y masivo");
var collectionPrint = await payrollClient.GetStringAsync(collectionsUrl + "?estado=CANCELADA&medio=FACTORING&print=true");
Check(collectionPrint.Contains("F001-3") && !collectionPrint.Contains("F001-1") && collectionPrint.Contains("data-report-csv"),
    "Impresion de Cobranza conserva filtros de estado y medio");
var collectionDetail = await payrollClient.GetStringAsync(collectionsUrl + "/3");
Check(collectionDetail.Contains("OP-FACTOR") && collectionDetail.Contains("90.00") && collectionDetail.Contains("100.00"),
    "El historial distingue el importe aplicado y el desembolso del lote");
var collectionFormUrl = collectionsUrl + "/Registrar?facturas=1&facturas=2";
var collectionForm = await payrollClient.GetStringAsync(collectionFormUrl);
Check(collectionForm.Contains("Registrar cobro masivo") && collectionForm.Contains("Rows[1].InvoiceId") &&
    collectionForm.Contains("data-collection-total"), "Cobranza presenta ambas facturas antes de confirmar");
var collectionSave = await PayrollPost(collectionsUrl + "/Guardar", new()
{
    ["OperationId"] = Guid.NewGuid().ToString(), ["Date"] = "2026-11-10", ["Method"] = "TRANSFERENCIA",
    ["Reference"] = "OP-DIRECTA", ["Rows[0].InvoiceId"] = "1", ["Rows[0].Amount"] = "20.50",
    ["Rows[1].InvoiceId"] = "2", ["Rows[1].Amount"] = "40.00"
}, collectionFormUrl);
Check(collectionSave.StatusCode == HttpStatusCode.Redirect &&
    payrollFactory.Commercial.SavedCollection is { Reference: "OP-DIRECTA", Method: "TRANSFERENCIA" } savedCollection &&
    savedCollection.Invoices.Sum(row => row.Importe) == 60.50m, "Cobranza envia una operacion con el importe de cada factura");
var collectionReceipt = await payrollClient.GetStringAsync(collectionSave.Headers.Location);
Check(collectionReceipt.Contains("OP-DIRECTA") && collectionReceipt.Contains("F001-1") &&
    collectionReceipt.Contains("F001-2") && collectionReceipt.Contains("60.50"),
    "Cobranza muestra el total y todas las facturas de la operacion");
var noFactoring=await payrollClient.GetStringAsync("/Comprobantes/ventas?sinFactoring=true");
Check(noFactoring.Contains("Sin factoring")&&payrollFactory.Commercial.WithoutFactoring,"El filtro anterior Sin factoring conserva su comportamiento");
var salesWithFactoring = await payrollClient.GetStringAsync("/Comprobantes/ventas?factoring=true");
Check(payrollFactory.Commercial.HasFactoring == true && salesWithFactoring.Contains("Estado de factoring")
    && salesWithFactoring.Contains("Fecha de desembolso") && salesWithFactoring.Contains("Lote 1")
    && salesWithFactoring.Contains("12/11/2026") && salesWithFactoring.Contains("factoring=true"),
    "El filtro Sí muestra estado y fecha de desembolso y se conserva al paginar");
var salesWithoutFactoring = await payrollClient.GetStringAsync("/Comprobantes/ventas?factoring=false");
Check(payrollFactory.Commercial.HasFactoring == false && salesWithoutFactoring.Contains("Sin factoring")
    && salesWithoutFactoring.Contains("factoring=false"), "El filtro No muestra las ventas sin factoring");

var ublSample="""
    <Invoice xmlns="urn:oasis:names:specification:ubl:schema:xsd:Invoice-2"
    xmlns:cbc="urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2"
    xmlns:cac="urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2">
    <cbc:ID>F001-0009</cbc:ID><cbc:IssueDate>2026-11-10</cbc:IssueDate><cbc:DueDate>2026-12-10</cbc:DueDate><cbc:InvoiceTypeCode>01</cbc:InvoiceTypeCode><cbc:DocumentCurrencyCode>PEN</cbc:DocumentCurrencyCode>
    <cac:AccountingSupplierParty><cac:Party><cac:PartyIdentification><cbc:ID>20100000001</cbc:ID></cac:PartyIdentification><cac:PartyLegalEntity><cbc:RegistrationName>Emisor</cbc:RegistrationName></cac:PartyLegalEntity></cac:Party></cac:AccountingSupplierParty>
    <cac:AccountingCustomerParty><cac:Party><cac:PartyIdentification><cbc:ID>20600000001</cbc:ID></cac:PartyIdentification><cac:PartyLegalEntity><cbc:RegistrationName>Receptor</cbc:RegistrationName></cac:PartyLegalEntity></cac:Party></cac:AccountingCustomerParty>
    <cac:PaymentTerms><cbc:ID>FormaPago</cbc:ID><cbc:PaymentMeansID>Credito</cbc:PaymentMeansID></cac:PaymentTerms>
    <cac:PaymentTerms><cbc:ID>Detraccion</cbc:ID><cbc:PaymentMeansID>022</cbc:PaymentMeansID><cbc:PaymentPercent>12</cbc:PaymentPercent><cbc:Amount currencyID="PEN">12.00</cbc:Amount></cac:PaymentTerms>
    <cac:LegalMonetaryTotal><cbc:PayableAmount>118.00</cbc:PayableAmount></cac:LegalMonetaryTotal>
    <cac:InvoiceLine><cbc:InvoicedQuantity unitCode="NIU">2</cbc:InvoicedQuantity><cbc:LineExtensionAmount>100.00</cbc:LineExtensionAmount><cac:Item><cbc:Description>Producto XML</cbc:Description></cac:Item><cac:Price><cbc:PriceAmount>50.00</cbc:PriceAmount></cac:Price></cac:InvoiceLine>
    </Invoice>
    """;
async Task<GestionServicios.Application.Billing.CommercialDocument> ParseCommercial(string xml,bool sales)
{
    using var stream=new MemoryStream(System.Text.Encoding.UTF8.GetBytes(xml));
    return await GestionServicios.Application.Billing.CommercialDocumentXml.ReadAsync(stream,sales,default);
}
var purchaseXml=await ParseCommercial(ublSample,false);
var saleXml=await ParseCommercial(ublSample,true);
Check(purchaseXml.RucHYT=="20600000001"&&saleXml.RucHYT=="20100000001"&&saleXml.CodigoDetraccion=="022"&&saleXml.PorcentajeDetraccion==12m&&saleXml.ImporteDetraccion==12m&&saleXml.DetraccionDocumento==12m&&purchaseXml.Detalle.Single().Cantidad==2m&&
    purchaseXml.FormaPago=="Crédito"&&purchaseXml.ImporteDetraccion==12m&&purchaseXml.Numero=="0009"&&purchaseXml.FechaVencimiento==new DateOnly(2026,12,10),"UBL distingue RUC HYT y obtiene pago, detracción y detalle");
var ncXml=ublSample.Replace("Invoice","CreditNote").Replace("CreditNotedQuantity","CreditedQuantity");
ncXml=ncXml.Replace("</CreditNote>","<cac:BillingReference><cac:InvoiceDocumentReference><cbc:ID>F001-0008</cbc:ID></cac:InvoiceDocumentReference></cac:BillingReference><cac:DiscrepancyResponse><cbc:Description>Devolución</cbc:Description></cac:DiscrepancyResponse></CreditNote>");
var ncParsed=await ParseCommercial(ncXml,true);
Check(ncParsed.Tipo=="07"&&ncParsed.ReferenciaNota=="F001-0008"&&ncParsed.MotivoNota=="Devolución","UBL importa nota de crédito con referencia y motivo");
try
{
    await ParseCommercial("<!DOCTYPE Invoice [<!ENTITY x SYSTEM 'file:///windows/win.ini'>]><Invoice>&x;</Invoice>",false);
    throw new InvalidOperationException("El lector aceptó un DTD");
}
catch(System.Xml.XmlException){Check(true,"El lector XML impide DTD y entidades externas");}

sealed class TestCustomerStoreFilters : ICustomerStoreFilters
{
    private static readonly CustomerStoreOption Client = new(1, "CLI01", "Cliente elegido");
    private static readonly CustomerStoreOption Store = new(2, "T02", "Tienda elegida", "D230");
    public Task<CustomerStoreOptions> ListAsync(string actor, long? clientId, string? search, int page, CancellationToken ct)
    {
        var option = clientId is null ? Client : Store;
        CustomerStoreOption[] rows = page == 1 && (search is null || option.Name.Contains(search, StringComparison.OrdinalIgnoreCase))
            ? [option] : [];
        return Task.FromResult(new CustomerStoreOptions(rows, rows.Length, page));
    }
    public Task<CustomerStoreSelection?> ResolveAsync(string actor, long? clientId, long? storeId, CancellationToken ct) =>
        Task.FromResult<CustomerStoreSelection?>((clientId, storeId) switch
        {
            (null, null) => new(),
            (1, null) => new(Client),
            (1, 2) => new(Client, Store),
            _ => null
        });
}

sealed class HytFactory(TestAccessRepository repository,bool turnstileEnabled=false,string siteKey="sitekey-prueba", FakeR2Objects? r2Objects=null) : WebApplicationFactory<WebEntryPoint>
{
    public StubCloudflareHandler Turnstile {get;}=new();
    public string FileRoot {get;}=Path.Combine(Path.GetTempPath(),"hyt-http-files-"+Guid.NewGuid().ToString("N"));
    public TestCommercialDocumentRepository Commercial {get;}=new();
    public TestInvoiceMarkRepository InvoiceMarks {get;}=new();
    public TestReportingRepository Reporting {get;}=new();
    public TestClock Clock { get; } = new();
    public TestMaintenanceRepository Maintenance { get; } = new();
    public TestTaxRateRepository TaxRates { get; } = new();
    public TestBudgetRepository Budgets { get; } = new();
    public TestDocumentRepository Documents {get;}=new();
    public TestCompanyRepository Company {get;}=new();
    protected override void Dispose(bool disposing)
    {
        base.Dispose(disposing);
        if(!disposing||!Directory.Exists(FileRoot))return;
        var absolute=Path.GetFullPath(FileRoot);var parent=Path.GetFullPath(Path.GetTempPath()).TrimEnd(Path.DirectorySeparatorChar);
        if(Path.GetDirectoryName(absolute)!=parent||!Regex.IsMatch(Path.GetFileName(absolute),@"^hyt-http-files-[a-f0-9]{32}$"))throw new InvalidOperationException("Ruta de archivos de prueba inesperada.");
        Directory.Delete(absolute,true);
    }
    protected override void ConfigureWebHost(IWebHostBuilder builder)
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory is not null && !File.Exists(Path.Combine(directory.FullName, "SistemaWebHYT.slnx"))) directory = directory.Parent;
        builder.UseEnvironment("Development").UseContentRoot(Path.Combine(directory!.FullName, "GestionServicios.Web"));
        builder.ConfigureAppConfiguration((_,configuration)=>configuration.AddInMemoryCollection(new Dictionary<string,string?>{["DocumentStorage:Root"]=FileRoot,["CloudflareTurnstile:Enabled"]=turnstileEnabled.ToString(),["CloudflareTurnstile:SiteKey"]=siteKey,["CloudflareTurnstile:SecretKey"]="secret-prueba",["CloudflareTurnstile:AllowedHostnames:0"]="localhost"}));
        builder.ConfigureLogging(logging => logging.SetMinimumLevel(LogLevel.Error));
        builder.ConfigureServices(services =>
        {
            services.AddHttpClient<GestionServicios.Web.Security.ITurnstileVerifier,GestionServicios.Web.Security.CloudflareTurnstileVerifier>().ConfigurePrimaryHttpMessageHandler(()=>Turnstile);
            services.AddControllersWithViews().AddApplicationPart(typeof(UiFixtureController).Assembly);
            services.RemoveAll<IAccessRepository>(); services.AddSingleton<IAccessRepository>(repository);
            services.RemoveAll<ISecurityAdministrationRepository>();
            services.AddSingleton<ISecurityAdministrationRepository>(new TestSecurityAdministration(repository));
            services.RemoveAll<ICustomerStoreFilters>(); services.AddSingleton<ICustomerStoreFilters, TestCustomerStoreFilters>();
            services.RemoveAll<IMaintenanceRepository>(); services.AddSingleton<IMaintenanceRepository>(Maintenance);
            services.RemoveAll<ITaxRateRepository>(); services.AddSingleton<ITaxRateRepository>(TaxRates);
            if (r2Objects is null)
            {
                services.RemoveAll<GestionServicios.Web.Services.IDocumentFileStore>();
                services.AddScoped<GestionServicios.Web.Services.IDocumentFileStore,GestionServicios.Web.Services.PrivateDocumentFileStore>();
            }
            else
            {
                services.RemoveAll<GestionServicios.Web.Services.IR2ObjectClient>();
                services.AddSingleton<GestionServicios.Web.Services.IR2ObjectClient>(r2Objects);
            }
            services.RemoveAll<GestionServicios.Application.Followup.IDocumentFileRepository>();services.AddSingleton<GestionServicios.Application.Followup.IDocumentFileRepository>(new TestDocumentFileRepository(Documents));
            services.RemoveAll<GestionServicios.Application.Followup.IDocumentRepository>(); services.AddSingleton<GestionServicios.Application.Followup.IDocumentRepository>(Documents);
            services.RemoveAll<GestionServicios.Application.Billing.ICollectionRepository>();
            services.AddSingleton<GestionServicios.Application.Billing.ICollectionRepository>(Commercial);
            services.RemoveAll<GestionServicios.Application.Billing.IFactoringRepository>();
            services.AddSingleton<GestionServicios.Application.Billing.IFactoringRepository>(Commercial);
            services.RemoveAll<GestionServicios.Application.Billing.ICommercialDocumentRepository>();
            services.AddSingleton<GestionServicios.Application.Billing.ICommercialDocumentRepository>(Commercial);
            services.RemoveAll<GestionServicios.Application.Billing.IInvoiceMarkRepository>();services.AddSingleton<GestionServicios.Application.Billing.IInvoiceMarkRepository>(InvoiceMarks);
            services.RemoveAll<GestionServicios.Application.Reporting.IReportingRepository>();services.AddSingleton<GestionServicios.Application.Reporting.IReportingRepository>(Reporting);
            services.RemoveAll<IBudgetRepository>(); services.AddSingleton<IBudgetRepository>(Budgets);
            services.RemoveAll<ICompanySettingsRepository>();services.AddSingleton<ICompanySettingsRepository>(Company);
            services.RemoveAll<TimeProvider>(); services.AddSingleton<TimeProvider>(Clock);
            var payroll = new TestPayrollRepository();
            services.RemoveAll<ISupplierPaymentsRepository>(); services.AddSingleton<ISupplierPaymentsRepository>(payroll);
            services.RemoveAll<IWorkersRepository>(); services.AddSingleton<IWorkersRepository>(payroll);
            services.RemoveAll<IPersonalPaymentsRepository>(); services.AddSingleton<IPersonalPaymentsRepository>(payroll);
            services.RemoveAll<IPayrollObligationsRepository>(); services.AddSingleton<IPayrollObligationsRepository>(payroll);
            services.RemoveAll<IPayrollConceptRepository>(); services.AddSingleton<IPayrollConceptRepository>(payroll);
            services.RemoveAll<ITelecreditRepository>(); services.AddSingleton<ITelecreditRepository>(payroll);
            services.RemoveAll<IPayPlanningRepository>(); services.AddSingleton<IPayPlanningRepository>(payroll);
            services.RemoveAll<IPayrollCatalogRepository>(); services.AddSingleton<IPayrollCatalogRepository>(payroll);
        });
    }
}

sealed class TestAccessRepository : IAccessRepository
{
    public string Password { get; } = Guid.NewGuid().ToString("N") + "aA1!";
    public bool AutoGrantDownload { get; set; } = true;
    private AccessAccount account = null!;
    public AccessAccount Account
    {
        get => account;
        set
        {
            var permissions = value.Permissions.ToHashSet(StringComparer.Ordinal);
            foreach (var module in new[] { "CLIENTES", "TIENDAS", "MATERIALES", "UNIDADES", "ZONAS", "TARIFARIOS",
                "PRESUPUESTOS", "OC_CLIENTE", "GUIAS", "CONFIRMACIONES", "EJECUCION" })
            {
                if (permissions.Contains(module + ".EDITAR"))
                {
                    permissions.Add(module + ".CREAR");
                    permissions.Add(module + ".MODIFICAR");
                    permissions.Add(module + ".ACTIVAR");
                    permissions.Add(module + ".CAMBIAR_ESTADO");
                }
                if (AutoGrantDownload && permissions.Contains(module + ".CONSULTAR")) permissions.Add(module + ".DESCARGAR");
            }
            if (permissions.Contains("REPORTES.CONSULTAR"))
            {
                permissions.Add("REPORTES.IMPRIMIR");
                if (permissions.Contains("PRESUPUESTOS.CONSULTAR")) permissions.Add("PRESUPUESTOS.IMPRIMIR");
            }
            account = value with { Permissions = permissions.ToArray() };
        }
    }
    public int NameLookups {get;private set;}
    public int Failures { get; private set; }
    public int Logouts { get; private set; }
    public bool Unavailable { get; set; }
    public TestAccessRepository()
    {
        Account = new("test-account", "operador", "Operador HYT", null, Guid.NewGuid().ToString("N"), true, null, ["Consulta"], ["CLIENTES.CONSULTAR"]);
        Account = Account with { PasswordHash = new PasswordHasher<AccessAccount>().HashPassword(Account, Password) };
    }
    public int LookupDelay {get;set;}
    public async Task<AccessAccount?> FindByNameAsync(string name, CancellationToken cancellationToken = default) {NameLookups++;if(LookupDelay>0)await Task.Delay(LookupDelay,cancellationToken);return name == "OPERADOR" ? Account : null;}
    public Task<AccessAccount?> FindByIdAsync(string id, CancellationToken cancellationToken = default)
        => Unavailable ? throw new InvalidOperationException("Repositorio de pruebas no disponible") : Task.FromResult<AccessAccount?>(id == Account.Id ? Account : null);
    public Task<bool> CompleteAttemptAsync(string id, string stamp, bool valid, string? upgradedHash, Guid correlationId, CancellationToken cancellationToken = default)
    {
        if (!valid) Failures++;
        return Task.FromResult(valid && Account.Active && stamp == Account.SecurityStamp && (Account.LockoutEnd is null || Account.LockoutEnd <= DateTimeOffset.UtcNow));
    }
    public Task RecordLogoutAsync(string id, Guid correlationId, CancellationToken cancellationToken = default) { Logouts++; return Task.CompletedTask; }
}

sealed class TestClock : TimeProvider
{
    private TimeSpan offset;
    public override DateTimeOffset GetUtcNow() => DateTimeOffset.UtcNow + offset;
    public void Advance(TimeSpan value) => offset += value;
    public void Reset() => offset = TimeSpan.Zero;
}
