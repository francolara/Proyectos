// Firma: FRANCO LARA | Create date: 12/12/2026 | Muestra el FICO junto al nombre de tienda en los listados de seguimiento y sus impresiones.
// Firma: FRANCO LARA | Create date: 08/12/2026 | Muestra la posicion y el importe del presupuesto en el listado y la impresion de OC. Coloca Posicion junto al numero de OC.
// Firma: FRANCO LARA - 02/12/2026 | Explica el requisito de envío al intentar registrar una OC o guía desde Seguimiento. Exige la aceptación al abrir un alta de Ejecución. Usa el avance documental para filtrar la OC del cliente y mostrar solo el siguiente paso disponible. Unifica el acceso a Guía y OC del cliente con Consultar según el permiso. Agrega la leyenda de estados de OC en el encabezado. Abre la guía desde la OC en el modo permitido por el perfil.
// Firma: FRANCO LARA - 17/11/2026 | Abre en la OC el diálogo Facturado para referencias manuales y de Emisión.
// Firma: FRANCO LARA - 10/11/2026 | Abre el comprobante emitido vinculado desde la acción Facturado de OC.
// Firma: FRANCO LARA - 06/11/2026 | OC enlazada automáticamente a la revisión de presupuesto asociada, sin selector editable. Listado OC sin columnas de registro, actualización ni responsable/fecha del marcado facturado. Consulta de comprobante y adjuntos OC/confirmación/Guía desde celdas. Estado OC en pop-up con trazabilidad y tarjetas enlazadas a presupuesto/Guía. Confirmación compacta en una sola columna abre consulta con fecha, datos y adjuntos. Nuevas cargas en carpetas de tipo y número de documento. Columna Facturado retirada; borde de confirmación/facturado según registro vigente. Guía compacta Sí/- abre consulta de registro y adjuntos. Guía sin estados, misma ficha en consulta bloqueada y edición. KPI OC y filtros de pendientes; adjuntos de Guía consultables desde grilla. Retira botón duplicado Ver confirmación, conservando consulta en la celda del número. Guía/Ejecución reutilizan ficha de consulta y edición en popup; consulta permite abrir edición.
using System.Security.Claims;
using System.Text.Json;
using GestionServicios.Web.Services;
using GestionServicios.Application.Budgets;
using GestionServicios.Application.Followup;
using GestionServicios.Application.Maintenance;
using GestionServicios.Web.Security;
using GestionServicios.Web.ViewModels.Budgets;
using GestionServicios.Web.ViewModels.Followup;
using GestionServicios.Web.ViewModels.Shared;
using GestionServicios.Web.ViewModels.Reporting;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
namespace GestionServicios.Web.Controllers;
// Firma: FRANCO LARA - 03/11/2026 | Listados, consulta, registro y edición documental con permisos, versiones, adjuntos privados y auditoría.
// Firma: FRANCO LARA - 05/11/2026 | Consulta por cliente, tienda y estado con navegación desde el panel.
// Firma: FRANCO LARA - 11/11/2026 | Reportes de OC y guías con los mismos filtros del listado.
[Authorize]
[Route("Seguimiento/{kind}")]
public sealed class FollowupController(IDocumentRepository repository,IDocumentFileRepository fileRepository,IDocumentFileStore files,TimeProvider clock,ICustomerStoreFilters customerStore):Controller
{
    private string Actor=>User.FindFirstValue(ClaimTypes.NameIdentifier)!;
    private DocumentKind? Allowed(string key)=>DocumentKind.All.FirstOrDefault(item=>item.Key==key&&User.HasClaim(AccessService.PermissionClaim,item.Permission+".CONSULTAR"));
    [HttpGet("")]
    public async Task<IActionResult> Index(string kind,string? search,DateOnly? from,DateOnly? to,int page=1,string? client=null,string? store=null,string? state=null,CancellationToken ct=default,bool print=false,long? clientId=null,long? storeId=null,bool uploadBatch=false,string? returnUrl=null,bool pendingUpload=false)
    {
        var definition=Allowed(kind);if(definition is null)return Forbid();
        if (uploadBatch && (definition.Code != "OC" || !CanEdit(definition))) return Forbid();
        if (state == ReportDisplay.PendingUploadState)
            (state, pendingUpload) = (null, true);
        if (pendingUpload && definition.Code != "OC") return BadRequest("El filtro de subida corresponde a órdenes de compra.");
        var lima=TimeZoneInfo.FindSystemTimeZoneById("America/Lima");var today=DateOnly.FromDateTime(TimeZoneInfo.ConvertTime(clock.GetUtcNow(),lima).DateTime);
        var first=from??today.AddMonths(-1);var last=to??today;
        if(definition.Code=="GUIA"&&!string.IsNullOrEmpty(state))return BadRequest("La guía no utiliza estados.");
        if(!ModelState.IsValid||client?.Length>200||store?.Length>200||state?.Length>40||page is <1 or >100000000||search?.Length>200||first>last||last==DateOnly.MaxValue)return BadRequest("Revisa los filtros.");
        if(definition.Code=="OC" && state is not (null or "CANCELADA") && !ReportDisplay.States("OC_CLIENTE").ContainsKey(state)) return BadRequest("Estado de OC no válido.");
        var supportsCustomerFilter = definition.Code is "OC" or "GUIA";
        if (clientId is <= 0 || storeId is <= 0 || !supportsCustomerFilter && (clientId.HasValue || storeId.HasValue))
            return BadRequest("Revisa el cliente y la tienda.");
        CustomerStoreSelection? selection;
        try { selection = await customerStore.ResolveAsync(Actor, clientId, storeId, ct); }
        catch (MaintenanceException error) { return Conflict(error.Message); }
        if (selection is null) return BadRequest("Selecciona una tienda del cliente indicado.");
        var customerFilter = new CustomerStoreFilterModel(selection, client, store);
        var start=new DateTimeOffset(TimeZoneInfo.ConvertTimeToUtc(first.ToDateTime(TimeOnly.MinValue),lima));
        var end=new DateTimeOffset(TimeZoneInfo.ConvertTimeToUtc(last.AddDays(1).ToDateTime(TimeOnly.MinValue),lima));
        var selectedState = ReportDisplay.StateFilterValue(state, pendingUpload);
        Task<DocumentPage> Load(int number) => repository.ListAsync(definition,Actor,start,end,search,number,state,
            null,ct,client,store,clientId:clientId,storeId:storeId,pendingUpload:pendingUpload);
        DocumentPage data;
        try
        {
            if (print)
            {
                if (definition.Code is not ("OC" or "GUIA")) return NotFound();
                if (!User.HasClaim(AccessService.PermissionClaim, "REPORTES.IMPRIMIR")) return Forbid();
                var rows = await ListingReport.AllAsync(async number =>
                {
                    var result = await Load(number);
                    return (result.Rows, result.Total);
                }, (System.Text.Json.JsonElement row) => row.GetProperty("Id").GetInt64());
                var summary = new List<string> { ListingReport.Range(first, last), ListingReport.Filter("Buscar", search) };
                if (selectedState is not null) summary.Add(ListingReport.Filter("Estado", ReportDisplay.State(selectedState)));
                if (pendingUpload && selectedState != ReportDisplay.PendingUploadState) summary.Add(ReportDisplay.PendingUploadFilter);
                if (customerFilter.ClientLabel is { } clientLabel) summary.Add(ListingReport.Filter("Cliente", clientLabel));
                if (customerFilter.StoreLabel is { } storeLabel) summary.Add(ListingReport.Filter("Tienda", storeLabel));
                var table = DocumentReport(definition, rows);
                if (definition.Code == "GUIA")
                    return View("ListingReport", new ListingReport(definition.Title, summary, rows.Count, table));
                var totals = rows.Where(row => ListingReport.Text(row, "CodigoMoneda").Length > 0)
                    .GroupBy(row => ListingReport.Text(row, "CodigoMoneda"))
                    .Select(group => new[] { group.Count().ToString(),
                        ReportDisplay.Money(group.Key, group.Sum(row => ListingReport.Amount(row, "Importe"))) });
                return View("ListingReport", new ListingReport(definition.Title, summary, rows.Count, table,
                    new ListingTable("Totales por moneda", ["Órdenes", "Importe sin IGV"], totals)));
            }
            data = await Load(page);
        }
        catch (MaintenanceException error) { return Conflict(error.Message); }
        var orderStates=ReportDisplay.States("OC_CLIENTE");
        var states=definition.Code switch{"GUIA"=>Array.Empty<string>(),"EJECUCION"=>["PENDIENTE","PROGRAMADA","EN_EJECUCION","TERMINADA","CANCELADA"],_=>["VIGENTE","RETIRADA"]};
        var stateOptions = definition.Code == "OC"
            ? ReportDisplay.StateOptions("OC_CLIENTE", includePendingUpload: true).Select(option => new FilterChoice(option.Key, option.Value))
            : states.Select(value => new FilterChoice(value, value.Replace('_',' ').ToLowerInvariant()));
        var stateFilter = new FilterSelect("state","Estado",selectedState??"",[new("","Todos"), ..stateOptions]);
        var query=new Dictionary<string,string>{["clientId"]=clientId?.ToString(System.Globalization.CultureInfo.InvariantCulture)??"",["storeId"]=storeId?.ToString(System.Globalization.CultureInfo.InvariantCulture)??"",["client"]=client??"",["store"]=store??"",["state"]=selectedState??"",["kind"]=kind,["search"]=search??"",["from"]=first.ToString("yyyy-MM-dd"),["to"]=last.ToString("yyyy-MM-dd")};
        if (pendingUpload && selectedState != ReportDisplay.PendingUploadState) query["pendingUpload"] = "true";
        if (uploadBatch && !print)
        {
            query["uploadBatch"] = "true";
            var safeReturn = Back(definition, returnUrl);
            query["returnUrl"] = safeReturn;
            return PartialView("_PlatformUpload", new PlatformUploadModel(data, query, safeReturn, today));
        }
        return View(new DocumentListModel(definition,new GridModel{
            Label=definition.Title,Controller="Followup",Page=page,TotalRecords=data.Total,Query=query,RowQuery=new(){["kind"]=kind},
            Headers=GridHeaders(definition),
            HeaderPartials=definition.Code=="OC"?new Dictionary<int,string>{[5]="_OrderStatusLegend"}:null,
            Rows=data.Rows.Select(row=>BuildRow(definition,row)).ToArray()
        },new FilterModel{CustomerStore=supportsCustomerFilter?customerFilter:null,Texts=supportsCustomerFilter?[]:[new("client","Cliente (nombre)",client??""),new("store","Tienda (nombre)",store??"")],
            Controller="Followup",WithDates=true,From=first,To=last,Search=search??"",Placeholder="Número, presupuesto, cliente o tienda",
            Selects=definition.Code=="GUIA"?[]:[stateFilter]},
            definition.Code=="OC"?orderStates.Select(item=>new StateKpi(item.Key,item.Value,data.StateCounts?.GetValueOrDefault(item.Key)??0)).ToArray():[]));
    }
    [HttpPost("MarcarSubida")]
    [ValidateAntiForgeryToken]
    [RequestSizeLimit(65536)]
    public async Task<IActionResult> MarkUpload(string kind, DateOnly? uploadDate, string? selection, string? returnUrl, CancellationToken ct)
    {
        var definition = Allowed(kind);
        if (definition?.Code != "OC" || !CanEdit(definition)) return Forbid();
        if (!ModelState.IsValid || uploadDate is null || string.IsNullOrEmpty(selection) || selection.Length > 40000)
            return BadRequest("Indica la fecha de subida y selecciona las órdenes.");

        PlatformUploadItem?[]? items;
        try { items = JsonSerializer.Deserialize<PlatformUploadItem?[]>(selection); }
        catch (JsonException) { return BadRequest("La selección de órdenes no es válida."); }
        if (items is null || items.Length is < 1 or > PlatformUploadModel.SelectionLimit)
            return BadRequest($"Selecciona entre 1 y {PlatformUploadModel.SelectionLimit} órdenes.");

        var orders = new Dictionary<long,OrderVersion>();
        foreach (var item in items)
        {
            if (item is null || !long.TryParse(item.Id, out var id) || id <= 0 || Version(item.Version) is not { } version
                || !orders.TryAdd(id, new(id, version)))
                return BadRequest("La selección de órdenes no es válida.");
        }

        try
        {
            var updated = await repository.MarkUploadAsync(Actor, uploadDate.Value, orders.Values.ToArray(), ct);
            TempData["SuccessMessage"] = updated switch
            {
                0 => "Las órdenes seleccionadas ya tenían esa fecha de subida.",
                1 => "Se guardó la fecha de subida de 1 OC.",
                _ => $"Se guardó la fecha de subida de {updated} OC."
            };
            return Json(new { redirect = Back(definition, returnUrl) });
        }
        catch (MaintenanceException error) { return Conflict(error.Message); }
    }

    private ListingTable DocumentReport(DocumentKind kind, IReadOnlyList<System.Text.Json.JsonElement> rows)
    {
        bool Has(string permission) => User.HasClaim(AccessService.PermissionClaim, permission + ".CONSULTAR");
        var guide = Has("GUIAS");
        var order = Has("OC_CLIENTE");
        var confirmation = Has("CONFIRMACIONES");
        var billed = Has("FACTURADO");
        if (kind.Code == "GUIA")
            return new(null, ["Guía / acta", "Fecha de guía", "Presupuesto", "Cliente", "Tienda", "OC del cliente", "Adjuntos"],
                rows.Select(row => new[] { ListingReport.Text(row,"NumeroDocumento"), ListingReport.Date(row,"FechaDocumento"),
                    ListingReport.Text(row,"PresupuestoNumero"), ListingReport.Text(row,"ClienteNombre"), StoreDisplay.FromRow(row),
                    order ? ListingReport.Text(row,"NumeroOCCliente") : "", ListingReport.Text(row,"Adjuntos") }));

        return new(null, ["OC del cliente", "Posición", "Emisión", "Recepción", "Subida a plataforma", "Presupuesto", "Cliente", "Tienda", "Estado", "Importe del presupuesto sin IGV", "Seguimiento"],
            rows.Select(row =>
            {
                row.TryGetProperty("Facturado", out var invoice);
                var references = new List<string>();
                void Add(string label, string value) { if (value.Length > 0) references.Add(label + " " + value); }
                if (guide) Add("Guía", ListingReport.Text(row,"NumeroGuia"));
                if (confirmation) Add("Confirmación", ListingReport.Text(row,"NumeroConfirmacion"));
                if (billed)
                {
                    var series = ListingReport.Text(invoice,"Serie");
                    var number = ListingReport.Text(invoice,"NumeroDocumento");
                    Add("Comprobante emitido", ListingReport.Text(row,"NumeroComprobante"));
                    if (number.Length > 0) Add("Comprobante", series.Length > 0 ? $"{series}-{number}" : number);
                }
                return new[] { ListingReport.Text(row,"NumeroDocumento"), ListingReport.Text(row,"Posicion"), ListingReport.Date(row,"FechaDocumento"), ListingReport.Date(row,"FechaRecepcionOC"), ReportDisplay.PlatformUpload(row),
                    ListingReport.Text(row,"PresupuestoNumero"), ListingReport.Text(row,"ClienteNombre"), StoreDisplay.FromRow(row),
                    ReportDisplay.State(ListingReport.Text(row,"Estado")),
                    ReportDisplay.Money(ListingReport.Text(row,"CodigoMoneda"),ListingReport.Amount(row,"Importe")), string.Join("\n", references) };
            }));
    }

    [HttpGet("{id:long}/CambiarEstado")]
    public async Task<IActionResult> StatePopup(string kind,long id,string? returnUrl=null,CancellationToken ct=default)
    {
        var definition=Allowed(kind);if(definition is null)return Forbid();if(id<=0||definition.Code!="OC")return BadRequest();
        try
        {
            var record=await repository.GetAsync(definition,Actor,id,null,1,ct);if(record is null)return NotFound();
            ViewData["StatePopup"]=true;ViewData["StateReturnUrl"]=Back(definition,returnUrl);
            return PartialView("_StatePopup",new DocumentDetailsModel(definition,record,1));
        }
        catch(MaintenanceException error){return Conflict(error.Message);}
    }
    private bool CanPrepareConfirmation(DocumentKind order, DocumentKind? guide) =>
        order.Code == "OC" && Has(order, "DESCARGAR") && guide is not null && Has(guide, "DESCARGAR");

    [HttpGet("{id:long}/PrepararEnvio")]
    [ResponseCache(NoStore = true, Location = ResponseCacheLocation.None)]
    public async Task<IActionResult> PrepareConfirmation(string kind, long id, CancellationToken ct)
    {
        var order = Allowed(kind);
        var guide = Allowed("guias");
        if (order is null || !CanPrepareConfirmation(order, guide)) return Forbid();
        if (id <= 0) return BadRequest();

        try
        {
            var record = await repository.GetAsync(order, Actor, id, null, 1, ct);
            if (record is null || !record.Data.TryGetProperty("Documento", out var document) ||
                document.ValueKind != JsonValueKind.Object) return NotFound();

            DocumentRecord? guideRecord = null;
            if (record.Data.TryGetProperty("GuiaId", out var guideId) &&
                guideId.ValueKind == JsonValueKind.Number && guideId.TryGetInt64(out var relatedId))
                guideRecord = await repository.GetAsync(guide!, Actor, relatedId, record.Data.GetProperty("PadreId").GetInt64(), 1, ct);

            var model = ConfirmationPacketModel.Create(record.Data, document,
                PacketFiles(record, order), guideRecord is null ? [] : PacketFiles(guideRecord, guide!));
            return View("PrepareConfirmation", model);
        }
        catch (MaintenanceException error) { return Conflict(error.Message); }
    }

    private IReadOnlyList<ConfirmationPacketFile> PacketFiles(DocumentRecord record, DocumentKind kind)
    {
        if (!record.Data.TryGetProperty("Adjuntos", out var attachments) || attachments.ValueKind != JsonValueKind.Array)
            return [];

        return attachments.EnumerateArray()
            .Where(file => !file.GetProperty("Retirado").GetBoolean())
            .Select(file => new ConfirmationPacketFile(
                BudgetRecord.Text(file, "NombreOriginal"),
                BudgetRecord.Text(file, "TipoContenido") == "application/pdf"
                    ? Url.Action(nameof(FileDocument), new { kind = kind.Key, fileId = file.GetProperty("ArchivoId").GetInt64(), download = true })
                    : null))
            .ToArray();
    }

    [HttpGet("{id:long}/Adjuntos")]
    public async Task<IActionResult> Attachments(string kind,long id,CancellationToken ct=default)
    {
        var definition=Allowed(kind);if(definition is null)return Forbid();if(id<=0)return BadRequest();
        try
        {
            var record=await repository.GetAsync(definition,Actor,id,null,1,ct);
            if(record is null)return NotFound();
            if(definition.Code=="GUIA")return Prepare(definition,record,record.Data.GetProperty("PadreId").GetInt64(),null,true,true);
            return PartialView("_AttachmentPopup",new DocumentDetailsModel(definition,record,1));
        }
        catch(MaintenanceException error){return Conflict(error.Message);}
    }
    [HttpGet("{id:long}")]
    public async Task<IActionResult> Details(string kind,long id,int auditPage=1,bool popup=false,string? returnUrl=null,CancellationToken ct=default)
    {
        var definition=Allowed(kind);if(definition is null)return Forbid();
        if(id<=0||auditPage is <1 or >100000000)return BadRequest();
        try
        {
            var record=await repository.GetAsync(definition,Actor,id,null,auditPage,ct);
            if(record is null)return NotFound();
            if(definition.Code is "GUIA" or "EJECUCION" || (definition.Code=="OC" && popup))return Prepare(definition,record,record.Data.GetProperty("PadreId").GetInt64(),returnUrl,popup,true);
            return View(new DocumentDetailsModel(definition,record,auditPage));
        }
        catch(MaintenanceException error){return Conflict(error.Message);}
    }
    private bool Has(DocumentKind kind, string action) => User.HasClaim(AccessService.PermissionClaim, kind.Permission + "." + action);
    private bool CanEdit(DocumentKind kind) => Has(kind, "MODIFICAR");
    private string Back(DocumentKind kind,string? returnUrl)=>Url.IsLocalUrl(returnUrl)?returnUrl!:Url.Action(nameof(Index),new{kind=kind.Key})!;
    private static byte[]? Version(string? value)
    {
        try{var bytes=Convert.FromBase64String(value??"");return bytes.Length==8?bytes:null;}catch(FormatException){return null;}
    }
    private IActionResult FormView(DocumentFormModel model)=>model.Popup?PartialView("_Form",model):View("Form",model);
    [HttpGet("Registro")]
    public async Task<IActionResult> Register(string kind,long parentId,string? returnUrl,bool popup=false,CancellationToken ct=default)
    {
        var definition=Allowed(kind);if(definition is null||!Has(definition, "CREAR") && !CanEdit(definition))return Forbid();
        if(parentId<=0)return BadRequest();
        try
        {
            var record=await repository.GetAsync(definition,Actor,null,parentId,1,ct);if(record is null)return NotFound();
            var exists = record.Data.TryGetProperty("Documento", out var document) && document.ValueKind == System.Text.Json.JsonValueKind.Object;
            if (!Has(definition, exists ? "MODIFICAR" : "CREAR")) return Forbid();
            if (!exists && definition.Code=="OC" && BudgetRecord.Text(record.Data,"EstadoPresupuesto")=="BORRADOR")
                return Conflict("Marca el presupuesto como Enviada e indica la fecha de envío antes de registrar este documento.");
            if (!exists && definition.Code=="EJECUCION" && !BudgetStates.CanRegisterExecution(BudgetRecord.Text(record.Data,"EstadoPresupuesto")))
                return Conflict("Registra la ejecución después de la aceptación y antes de facturar el presupuesto.");
            if (!exists && definition.Code=="CONFIRMACION" && BudgetRecord.Text(record.Data,"AvanceEjecucion")!="EJECUTADO")
                return Conflict("Registra el término de la ejecución del presupuesto antes de confirmar la OC.");
            return Prepare(definition,record,parentId,returnUrl,popup);
        }
        catch(MaintenanceException error){return Conflict(error.Message);}
    }
    [HttpGet("{id:long}/Editar")]
    public async Task<IActionResult> Edit(string kind,long id,string? returnUrl,bool popup=false,CancellationToken ct=default)
    {
        var definition=Allowed(kind);if(definition is null||!CanEdit(definition))return Forbid();if(id<=0)return BadRequest();
        try
        {
            var record=await repository.GetAsync(definition,Actor,id,null,1,ct);if(record is null)return NotFound();
            return Prepare(definition,record,record.Data.GetProperty("PadreId").GetInt64(),returnUrl,popup);
        }
        catch(MaintenanceException error){return Conflict(error.Message);}
    }
    private IActionResult Prepare(DocumentKind kind,DocumentRecord record,long parentId,string? returnUrl,bool popup,bool readOnly=false)
    {
        var input=new DocumentInputModel{OperationId=Guid.NewGuid(),ParentId=parentId,ParentVersion=BudgetRecord.Text(record.Data,"VersionPadre"),ReturnUrl=Back(kind,returnUrl)};
        if(record.Data.TryGetProperty("Documento",out var document)&&document.ValueKind==System.Text.Json.JsonValueKind.Object)
        {
            input.Id=document.GetProperty(DocumentFields.PrimaryKey(kind)).GetInt64();input.OriginalVersion=BudgetRecord.Text(document,"VersionFila");
            foreach(var field in DocumentFields.For(kind))
            {
                var value=BudgetRecord.Text(document,field.Name);
                input.Fields[field.Name]=field.Kind=="Date"&&value.Length>=10?value[..10]:value;
            }
        }
        else
        {
            var today=DateOnly.FromDateTime(TimeZoneInfo.ConvertTime(clock.GetUtcNow(),TimeZoneInfo.FindSystemTimeZoneById("America/Lima")).DateTime).ToString("yyyy-MM-dd");
            foreach(var field in DocumentFields.For(kind))input.Fields[field.Name]=field.Required&&field.Kind=="Date"?today:null;
            if(kind.Code=="OC")input.Fields["RevisionId"]=BudgetRecord.Text(record.Data,"RevisionPresupuestoId");
        }
        return FormView(new(kind,input,record,popup,readOnly));
    }
    [HttpPost("Guardar")]
    [RequestSizeLimit(18874368)]
    public async Task<IActionResult> Save(string kind,DocumentInputModel input,bool popup=false,CancellationToken ct=default)
    {
        var definition=Allowed(kind);if(definition is null||!Has(definition, input.Id.HasValue ? "MODIFICAR" : "CREAR"))return Forbid();
        var parentVersion=Version(input.ParentVersion);var originalVersion=Version(input.OriginalVersion);
        if(input.ParentId<=0||input.Id is <=0||input.OperationId==Guid.Empty||parentVersion is null||(input.Id.HasValue&&originalVersion is null))return BadRequest("Vuelve a abrir el registro.");
        if(input.RemovedFiles.Count>200||input.RemovedFiles.Any(id=>id<=0))return BadRequest("Selección de archivos no válida.");
        // Firma: FRANCO LARA | Create date: 10/12/2026 | Conserva la edición de adjuntos de OC facturadas y abre la preparación del PDF para confirmación en una pestaña nueva con los permisos de descarga de OC y Guía. Muestra el símbolo junto al importe, conserva los filtros de cliente y tienda y registra la subida a plataforma por selección de OC. Incluye las pendientes en el desplegable Estado. En el listado de OC muestra el número de guía como enlace y el importe del presupuesto sin IGV.
        var billedOrder=false;
        if(definition.Code=="OC")
        {
            DocumentRecord? context;
            try{context=await repository.GetAsync(definition,Actor,input.Id,input.ParentId,1,ct);}catch(MaintenanceException error){return Conflict(error.Message);}
            if(context is null)return NotFound();
            billedOrder=input.Id.HasValue && BudgetRecord.Text(context.Data,"EstadoComercialOC")=="FACTURADO";
            input.Fields["RevisionId"]=input.Id.HasValue&&context.Data.TryGetProperty("Documento",out var linked)&&linked.ValueKind==System.Text.Json.JsonValueKind.Object
                ?BudgetRecord.Text(linked,"RevisionId"):BudgetRecord.Text(context.Data,"RevisionPresupuestoId");
        }
        var validated=DocumentFields.Validate(definition,input.Fields,input.MotivoCambio,input.Id.HasValue,billedOrder);
        foreach(var issue in validated.Issues)ModelState.AddModelError(issue.Field=="MotivoCambio"?issue.Field:"Fields["+issue.Field+"]",issue.Message);
        input.ReturnUrl=Back(definition,input.ReturnUrl);
        if(ModelState.IsValid)
        {
            try
            {
                if(input.Attachment is not null)
                {
                    var numberField=definition.Code switch{"OC"=>"NumeroOCCliente","GUIA"=>"NumeroActa","CONFIRMACION"=>"NumeroConfirmacion",_=>throw new MaintenanceException("Tipo de adjunto no válido.")};
                    var folder=DocumentUploadRules.Folder(definition.Code,Convert.ToString(validated.Values[numberField])??"");
                    validated.Values["Adjunto"]=await files.SaveAsync(input.Attachment,definition,input.OperationId,ct,folder);
                }
                validated.Values["RetirarAdjuntos"]=input.RemovedFiles.Distinct().ToArray();
                var saved=await repository.SaveAsync(definition,Actor,input.ParentId,parentVersion,System.Text.Json.JsonSerializer.Serialize(validated.Values),input.OperationId,input.Id,originalVersion,ct);
                TempData["SuccessMessage"] = "Documento guardado.";
                if(popup)return Json(new{redirect=input.ReturnUrl});
                return RedirectToAction(nameof(Details),new{kind,id=saved.Id});
            }
            catch(MaintenanceException error){ModelState.AddModelError("",error.Message);}
        }
        DocumentRecord? record;
        try{record=await repository.GetAsync(definition,Actor,input.Id,input.ParentId,1,ct);}catch(MaintenanceException error){return Conflict(error.Message);}
        if(record is null)return NotFound();
        // Mantener las versiones enviadas: nunca reemplazar un token obsoleto por uno actual al reintentar.
        Response.StatusCode=422;return FormView(new(definition,input,record,popup));
    }    private IReadOnlyList<GridAction> RowActions(DocumentKind kind,System.Text.Json.JsonElement row)
    {
        var id=BudgetRecord.Text(row,"Id");var actions=new List<GridAction>();
        var returnUrl=Request.Path+Request.QueryString;
        if(kind.Code is "GUIA" or "OC")
            actions.Add(new("Consultar",Url.Action(CanEdit(kind)?nameof(Edit):nameof(Details),new{kind=kind.Key,id,returnUrl,popup=true})!,true));
        else
        {
            if(kind.Code=="EJECUCION")actions.Add(new("Ver",Url.Action(nameof(Details),new{kind=kind.Key,id,returnUrl,popup=true})!,true));
            if(CanEdit(kind))actions.Add(new("Editar",Url.Action(nameof(Edit),new{kind=kind.Key,id,returnUrl,popup=true})!,true));
        }
        if(kind.Code!="OC") return actions;
        if (CanPrepareConfirmation(kind, Allowed("guias")))
            actions.Add(new("Preparar envío para confirmación", Url.Action(nameof(PrepareConfirmation), new { kind = kind.Key, id })!, NewTab: true));

        var state=BudgetRecord.Text(row,"Estado");
        if(state=="REGISTRADA" && User.HasClaim(AccessService.PermissionClaim,"EJECUCION.CONSULTAR"))
        {
            var hasExecution=long.TryParse(BudgetRecord.Text(row,"EjecucionId"),out _);
            if(User.HasClaim(AccessService.PermissionClaim,hasExecution?"EJECUCION.MODIFICAR":"EJECUCION.CREAR"))
                actions.Add(new("Ejecutar",Url.Action(nameof(Register),new{kind="ejecucion",parentId=BudgetRecord.Text(row,"PresupuestoId"),returnUrl,popup=true})!,true,HasRecord:hasExecution));
        }
        if(state=="EJECUTADO" && User.HasClaim(AccessService.PermissionClaim,"CONFIRMACIONES.CONSULTAR")
            && User.HasClaim(AccessService.PermissionClaim,"CONFIRMACIONES.CREAR"))
            actions.Add(new("Confirmación del cliente",Url.Action(nameof(Register),new{kind="confirmaciones",parentId=id,returnUrl,popup=true})!,true));

        if(User.HasClaim(AccessService.PermissionClaim,"FACTURADO.CONSULTAR"))
        {
            var billed=state=="FACTURADO";
            var canBill=state=="CONFIRMADO" && row.TryGetProperty("GuiaVigente",out var guide)
                && guide.ValueKind==System.Text.Json.JsonValueKind.True && User.HasClaim(AccessService.PermissionClaim,"FACTURADO.EDITAR");
            if(billed || canBill)
                actions.Add(new(billed?"Facturado":"Pendiente de facturar",Url.Action("Index","InvoiceMark",new{orderId=id,returnUrl,popup=true})!,true,HasRecord:billed));
        }
        return actions;
    }    [HttpGet("Archivos/{fileId:long}")]
    public async Task<IActionResult> FileDocument(string kind,long fileId,bool download=false,CancellationToken ct=default)
    {
        var definition=Allowed(kind);if(definition is null || download && !Has(definition, "DESCARGAR"))return Forbid();if(fileId<=0)return BadRequest();
        try
        {
            var file=await fileRepository.GetAsync(definition,Actor,fileId,ct,download);if(file is null)return NotFound();
            var bytes=await files.ReadAsync(file.Metadata,ct);if(bytes is null)return NotFound("El archivo no está disponible.");
            Response.Headers["X-Content-Type-Options"]="nosniff";Response.Headers["Cache-Control"]="private, no-store";
            Response.Headers["Content-Security-Policy"]="sandbox; default-src 'none'; frame-ancestors 'self'";
            return download?File(bytes,file.Metadata.TipoContenido,file.Metadata.NombreOriginal):File(bytes,file.Metadata.TipoContenido);
        }
        catch(MaintenanceException error){return Conflict(error.Message);}
    }    [HttpPost("{id:long}/Estado")]
    public async Task<IActionResult> ChangeState(string kind,long id,long parentId,string? parentVersion,string? originalVersion,Guid operationId,string? state,DateOnly? eventDate,string? responsible,string? reason,bool popup=false,string? returnUrl=null,CancellationToken ct=default)
    {
        var definition=Allowed(kind);if(definition is null||!Has(definition, definition.Code == "OC" ? "CAMBIAR_ESTADO" : "MODIFICAR"))return Forbid();
        if(definition.Code=="GUIA")return BadRequest("La guía no utiliza estados.");
        var parent=Version(parentVersion);var original=Version(originalVersion);
        if(!ModelState.IsValid||id<=0||parentId<=0||parent is null||original is null||operationId==Guid.Empty||eventDate is null||string.IsNullOrWhiteSpace(state)||state.Length>40||string.IsNullOrWhiteSpace(responsible)||responsible.Length>150||reason?.Length>2000)return BadRequest("Revisa la fecha, responsable y estado seleccionado.");
        try{await repository.ChangeStateAsync(definition,Actor,id,parentId,parent,original,operationId,state,eventDate.Value,responsible.Trim(),reason?.Trim(),ct);TempData["SuccessMessage"]="Cambio de estado registrado.";}
        catch(MaintenanceException error){if(popup)return Conflict(error.Message);TempData["DocumentNotice"]=error.Message;}
        if(popup)return Json(new{redirect=Back(definition,returnUrl)});
        return RedirectToAction(nameof(Details),new{kind,id});
    }    private GridRow BuildRow(DocumentKind kind,System.Text.Json.JsonElement row)
    {
        var cellActions=new Dictionary<int,GridCellAction>();
        var cells=new[]{"NumeroInterno","NumeroDocumento","PresupuestoNumero","ClienteNombre","Estado","FechaDocumento","FechaRegistro","UsuarioRegistro","FechaActualizacion","UsuarioActualizacion","Adjuntos"}.Where(name=>(kind.Code!="OC"||name is not ("FechaRegistro" or "UsuarioRegistro" or "FechaActualizacion" or "UsuarioActualizacion"))&&(kind.Code!="GUIA"||name!="Estado")).Select(name=>name=="ClienteNombre"?BudgetRecord.Text(row,name)+" / "+StoreDisplay.FromRow(row):DocumentDetailsModel.Display(row,name)).ToList();
        if(kind.Code=="OC")
        {
            cells.Insert(2, DocumentDetailsModel.Display(row,"Posicion"));
            cells[5]=ReportDisplay.State(BudgetRecord.Text(row,"Estado"));
            if(User.HasClaim(AccessService.PermissionClaim,"PRESUPUESTOS.CONSULTAR")&&long.TryParse(BudgetRecord.Text(row,"PresupuestoId"),out var budgetId))
                cellActions[3]=new(Url.Action("Details","Budget",new{id=budgetId})!,Label:"Abrir presupuesto",Navigate:true);
            cells.Add(ReportDisplay.Money(BudgetRecord.Text(row,"CodigoMoneda"),ListingReport.Amount(row,"Importe"),"—"));
            var confirmation=BudgetRecord.Text(row,"NumeroConfirmacion");cells.Add(string.IsNullOrEmpty(confirmation)?"Pendiente":confirmation);
            if(long.TryParse(BudgetRecord.Text(row,"Adjuntos"),out var ocFiles)&&ocFiles>0)
                cellActions[7]=new(Url.Action(nameof(Attachments),new{kind="oc-cliente",id=BudgetRecord.Text(row,"Id")})!,Label:"Ver adjuntos de la OC");
            if(User.HasClaim(AccessService.PermissionClaim,"CONFIRMACIONES.CONSULTAR")&&long.TryParse(BudgetRecord.Text(row,"ConfirmacionId"),out var confirmationId))
            {
                var canEditConfirmation=BudgetRecord.Text(row,"Estado")=="CONFIRMADO" && User.HasClaim(AccessService.PermissionClaim,"CONFIRMACIONES.MODIFICAR");
                cellActions[cells.Count-1]=canEditConfirmation
                    ? new(Url.Action(nameof(Edit),new{kind="confirmaciones",id=confirmationId,returnUrl=Request.Path+Request.QueryString,popup=true})!,Label:"Consultar confirmación")
                    : new(Url.Action(nameof(Attachments),new{kind="confirmaciones",id=confirmationId})!,Label:"Ver confirmación y adjuntos");
            }
            if (User.HasClaim(AccessService.PermissionClaim, "GUIAS.CONSULTAR")
                && long.TryParse(BudgetRecord.Text(row, "GuiaId"), out var guideId) && guideId > 0)
            {
                var guideNumber = BudgetRecord.Text(row, "NumeroGuia");
                var guideText = string.IsNullOrWhiteSpace(guideNumber) ? "Guía" : guideNumber;
                cells.Add(guideText);
                var guideUrl = User.HasClaim(AccessService.PermissionClaim, "GUIAS.MODIFICAR")
                    ? Url.Action(nameof(Edit), new { kind = "guias", id = guideId, returnUrl = Request.Path + Request.QueryString, popup = true })
                    : Url.Action(nameof(Attachments), new { kind = "guias", id = guideId });
                cellActions[cells.Count - 1] = new(guideUrl!, Label: $"Consultar guía y adjuntos ({guideText})", CssClass: "hyt-guide-link");
            }
            else
            {
                cells.Add("-");
            }
            cells.Add(ReportDisplay.PlatformUpload(row));
        }
        if(kind.Code=="GUIA"&&long.TryParse(BudgetRecord.Text(row,"Adjuntos"),out var filesCount)&&filesCount>0)
            cellActions[cells.Count-1]=new(Url.Action(nameof(Attachments),new{kind="guias",id=BudgetRecord.Text(row,"Id")})!,Label:"Ver adjuntos de la guía");
        return new(BudgetRecord.Text(row,"Id"),cells,CanView:kind.Code is not ("OC" or "GUIA" or "EJECUCION"),Actions:RowActions(kind,row),CellActions:cellActions);
    }    [HttpGet("Expediente")]
    public async Task<IActionResult> Context(string kind,long parentId,CancellationToken ct=default)
    {
        var definition=Allowed(kind);if(definition is null)return Forbid();if(parentId<=0)return BadRequest();
        try
        {
            var record=await repository.GetAsync(definition,Actor,null,parentId,1,ct);
            if(record is null||!record.Data.TryGetProperty("Documento",out var document)||document.ValueKind!=System.Text.Json.JsonValueKind.Object)return NotFound("Todavía no se ha registrado este documento.");
            return RedirectToAction(nameof(Details),new{kind,id=document.GetProperty(DocumentFields.PrimaryKey(definition)).GetInt64()});
        }
        catch(MaintenanceException error){return Conflict(error.Message);}
    }    private IReadOnlyList<string> GridHeaders(DocumentKind kind)
    {
        var headers=(kind.Code=="OC"?new[]{"Registro interno","OC del cliente","Posición","Presupuesto","Cliente / tienda","Estado","Emisión","Adjuntos","Importe del presupuesto sin IGV","Confirmación del cliente","Guía","Subida a plataforma"}:new[]{"Registro","Documento","Presupuesto","Cliente / tienda","Estado","Fecha","Registro","Registrado por","Actualización","Actualizado por","Adjuntos"}).ToList();
        if(kind.Code=="GUIA")headers.Remove("Estado");
        return headers;
    }}