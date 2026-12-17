// Firma: FRANCO LARA | Create date: 17/12/2026 | Abre los presupuestos del listado en modo consulta y valida permisos, versión y confirmación del cambio de tipo o eliminación. Acepta observación opcional en ambos cambios de estado.
// Firma: FRANCO LARA | Create date: 12/12/2026 | Muestra el FICO junto al nombre de tienda en el listado de presupuestos y su impresión.
// Firma: FRANCO LARA | Create date: 10/12/2026 | Muestra el símbolo junto al importe y permite filtrar por cliente y tienda en el listado de presupuestos y su impresión.
// Firma: FRANCO LARA | Create date: 09/12/2026 | Muestra la fecha de emisión después de cliente y tienda en el listado y su impresión.
// Firma: FRANCO LARA | Create date: 08/12/2026 | Indica que el buscador de presupuestos admite el numero de guia. Muestra el total sin IGV en el listado y su impresion. Ordena Ejecucion, Guia, Fecha de envio, OC cliente y Facturado. Inicializa la fecha de solicitud y valida la fecha de ejecucion al crear emergencias. Muestra la fecha de termino en el listado.
// Firma: FRANCO LARA - 02/12/2026 | Unifica los accesos de la grilla en Consultar, con edición según el permiso y estado del presupuesto. Coordina el flujo comercial, las fechas y observaciones de los cambios manuales y las acciones documentales. Muestra el alta de Ejecución a partir de la aceptación y antes de facturar. Muestra la fecha y hora de envío en el listado y su impresión. Muestra Ejecutado en el presupuesto y en la impresión del listado. Abre la Guía editable a quien puede modificarla desde Presupuestos.
// Firma: FRANCO LARA - 17/11/2026 | Precarga y recupera la firma elegida del presupuesto.
// Firma: FRANCO LARA - 06/11/2026 | Consulta de tarifas genéricas con cliente pendiente; cambio de moneda automático en detalle neto. Estados desde listado, nombres comerciales y edición de observados. Botón y columna documental identificados como Guía. Botones documentales con borde rojo cuando existen y acceso directo al detalle/adjuntos. Columna Revisión retirada del listado de presupuestos. OC registrada abre el mismo pop-up de edición que su listado, con retorno a presupuestos. KPI SQL por estado, tipo y pendientes; sin filtros visibles separados de cliente/tienda. Guía abre consulta compartida en popup; Ejecución abre ficha de registro/edición sin pantalla antigua de estados.
using System.Globalization;
using System.Security.Claims;
using System.Text.Json;
using GestionServicios.Application.Budgets;
using GestionServicios.Application.Maintenance;
using GestionServicios.Web.Security;
using GestionServicios.Web.ViewModels.Budgets;
using GestionServicios.Web.ViewModels.Shared;
using GestionServicios.Web.ViewModels.Reporting;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;

namespace GestionServicios.Web.Controllers;

// Firma: FRANCO LARA - 03/11/2026 | Presupuestos MVC con filtros UTC, ayudas, validación y acciones auditadas.
// Firma: FRANCO LARA - 05/11/2026 | Consulta por cliente, tienda y estado con navegación desde el panel. Direcciones completas y consideraciones predeterminadas al crear presupuesto. Detalle neto editable y ayuda de tarifas por material.
// Firma: FRANCO LARA - 11/11/2026 | Imprime todos los presupuestos de la consulta activa.
[Authorize(Policy="perm:PRESUPUESTOS.CONSULTAR")]
[Route("Presupuestos")]
public sealed class BudgetController(IBudgetRepository repository,TimeProvider clock,ICustomerStoreFilters customerStore):Controller
{
    private string Actor=>User.FindFirstValue(ClaimTypes.NameIdentifier)!;
    private bool CanEdit => Has("PRESUPUESTOS.MODIFICAR");
    private bool Has(string permission) => User.HasClaim(AccessService.PermissionClaim, permission);
    private static readonly TimeZoneInfo Lima=TimeZoneInfo.FindSystemTimeZoneById("America/Lima");
    private DateOnly Today=>DateOnly.FromDateTime(TimeZoneInfo.ConvertTime(clock.GetUtcNow(),Lima).DateTime);
    private string Back(string? url)=>Url.IsLocalUrl(url)?url!:Url.Action(nameof(Index))!;
    private static bool Date(string? text,out DateOnly date)=>DateOnly.TryParseExact(text,"yyyy-MM-dd",CultureInfo.InvariantCulture,DateTimeStyles.None,out date);

    [HttpGet("")]
    public async Task<IActionResult> Index(string? search,DateOnly? from,DateOnly? to,int page=1,string? client=null,string? store=null,string? state=null,string? type=null,bool pendingGuide=false,bool pendingOrder=false,CancellationToken ct=default,bool print=false,long? clientId=null,long? storeId=null)
    {
        var first=from??Today.AddMonths(-1);var last=to??Today;
        if(type is not (null or "INVITACION" or "EMERGENCIA"))return BadRequest("Tipo de atención no válido.");
        if(!ModelState.IsValid||(state is not null && !BudgetStates.Labels.ContainsKey(state))||client?.Length>200||store?.Length>200||state?.Length>40||page is <1 or >100000000||search?.Length>200||first>last||last==DateOnly.MaxValue)return BadRequest("Revisa los filtros.");
        if (clientId is <= 0 || storeId is <= 0) return BadRequest("Revisa el cliente y la tienda.");
        CustomerStoreSelection? selection;
        try { selection = await customerStore.ResolveAsync(Actor, clientId, storeId, ct); }
        catch (MaintenanceException error) { return Conflict(error.Message); }
        if (selection is null) return BadRequest("Selecciona una tienda del cliente indicado.");
        var customerFilter = new CustomerStoreFilterModel(selection, client, store);
        var start=new DateTimeOffset(TimeZoneInfo.ConvertTimeToUtc(first.ToDateTime(TimeOnly.MinValue),Lima));
        var end=new DateTimeOffset(TimeZoneInfo.ConvertTimeToUtc(last.AddDays(1).ToDateTime(TimeOnly.MinValue),Lima));
        Task<BudgetPage> Load(int number) => repository.ListAsync(Actor,start,end,search,number,state,ct,client,store,type,pendingGuide,pendingOrder,clientId,storeId);
        if (print)
        {
            if (!Has("REPORTES.IMPRIMIR")) return Forbid();
            try
            {
                var rows = await ListingReport.AllAsync(async number =>
                {
                    var result = await Load(number);
                    return (result.Rows, result.Total);
                }, (BudgetListItem row) => row.BudgetId);
                var summary = new List<string> { ListingReport.Range(first, last), ListingReport.Filter("Buscar", search),
                    ListingReport.Filter("Tipo", type), ListingReport.Filter("Estado", state is null ? null : BudgetStates.Label(state)) };
                if (customerFilter.ClientLabel is { } clientLabel) summary.Add(ListingReport.Filter("Cliente", clientLabel));
                if (customerFilter.StoreLabel is { } storeLabel) summary.Add(ListingReport.Filter("Tienda", storeLabel));
                if (pendingGuide) summary.Add("Pendiente de guía");
                if (pendingOrder) summary.Add("Pendiente de OC del cliente");
                return View("ListingReport", new ListingReport("Presupuestos", summary, rows.Count,
                    new(null, ["Presupuesto", "Registro", "Cliente", "Tienda", "Fecha de emisión", "Descripción", "Tipo / estado", "Total sin IGV", "Seguimiento"],
                        rows.Select(row => new[] { row.Number, PeruDate.Display(row.CreatedAt), row.ClientName, StoreDisplay.Label(row.StoreName,row.StoreFico), row.IssuedOn?.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) ?? "—", row.Description,
                            $"{row.Type}\n{BudgetStates.Label(row.State)}", ReportDisplay.Money(row.Currency, row.Net, "Precio pendiente"),
                            string.Join("\n", new[] {
                                row.ExecutionEndedOn is { } endedOn ? "Ejecución " + endedOn.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : null,
                                row.GuideNumber is null ? null : "Guía " + row.GuideNumber,
                                row.SentOn is null ? null : "Envío " + BudgetStates.FormatSendDate(row.SentOn.Value,row.SentTime),
                                row.CustomerOrderNumber is null ? null : "OC " + row.CustomerOrderNumber,
                                Has("FACTURADO.CONSULTAR") && row.Invoiced ? (row.InvoiceReferences is null ? "Facturado" : "Comprobante " + row.InvoiceReferences) : null
                            }.Where(item => item is not null)) })),
                    new("Totales por moneda", ["Presupuestos", "Total sin IGV", "Precios pendientes"],
                        rows.GroupBy(row => row.Currency).Select(group => new[] { group.Count().ToString(),
                            ReportDisplay.Money(group.Key, group.Sum(row => row.Net)), group.Count(row => row.Net is null).ToString() }))));
            }
            catch (MaintenanceException error) { return Conflict(error.Message); }
        }
        var data=await Load(page);
        var returnUrl=Url.Action(nameof(Index),new {search,client,store,clientId,storeId,state,type,pendingGuide,pendingOrder,from=first.ToString("yyyy-MM-dd"),to=last.ToString("yyyy-MM-dd"),page})!;
        return View(new BudgetListModel(new GridModel
        {
            Label="Presupuestos",Controller="Budget",ConsultEditAction=nameof(Details),Page=page,TotalRecords=data.Total,
            Headers=["Presupuesto","Cliente / tienda","Fecha de emisión","Tipo","Estado","Total sin IGV","Ejecución","Guía","Fecha de envío","OC cliente","Facturado"],
            HeaderPartials=new Dictionary<int,string> { [4]="_StatusLegend" },
            Rows=data.Rows.Select(row=>new GridRow(row.BudgetId.ToString(),[row.Number,row.ClientName+" / "+StoreDisplay.Label(row.StoreName,row.StoreFico),
                row.IssuedOn?.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)??"—",row.Type,BudgetStates.Label(row.State),ReportDisplay.Money(row.Currency,row.Net,"Precio pendiente"),row.ExecutionEndedOn?.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)??"-",row.GuideNumber??"Sin guía",
                row.SentOn is { } sentOn ? BudgetStates.FormatSendDate(sentOn,row.SentTime) : "—",row.CustomerOrderNumber??"Sin OC",Has("FACTURADO.CONSULTAR")?(row.Invoiced?"Sí":"Pendiente"):"—"],Actions:DocumentActions(row,returnUrl))).ToArray(),
            Query=new() { ["clientId"]=clientId?.ToString(System.Globalization.CultureInfo.InvariantCulture)??"",["storeId"]=storeId?.ToString(System.Globalization.CultureInfo.InvariantCulture)??"",["type"]=type??"",["pendingGuide"]=pendingGuide.ToString().ToLowerInvariant(),["pendingOrder"]=pendingOrder.ToString().ToLowerInvariant(),["client"]=client??"",["store"]=store??"",["state"]=state??"",["search"]=search??"",["from"]=first.ToString("yyyy-MM-dd"),["to"]=last.ToString("yyyy-MM-dd") },RowQuery=new() { ["returnUrl"]=returnUrl }
        },new FilterModel { CustomerStore=customerFilter, Checks=[new("pendingGuide","Pendiente de guía",pendingGuide),new("pendingOrder","Pendiente de OC del cliente",pendingOrder)],Selects=[new("type","Tipo",type??"",[new("","Todos"),new("INVITACION","Invitación"),new("EMERGENCIA","Emergencia")]),new("state","Estado",state??"",new[] { new FilterChoice("", "Todos") }.Concat(BudgetStates.Labels.Select(pair => new FilterChoice(pair.Key, pair.Value))).ToArray())],Controller="Budget",Search=search??"",WithDates=true,From=first,To=last,Placeholder="Número, descripción, partida, cliente, tienda o guía" },Has("PRESUPUESTOS.CREAR"),BudgetStates.Labels.Select(pair=>new StateKpi(pair.Key,pair.Value,data.StateCounts?.GetValueOrDefault(pair.Key)??0)).ToArray()));
    }

    [HttpGet("Nuevo")]
    [Authorize(Policy="perm:PRESUPUESTOS.CREAR")]
    public async Task<IActionResult> New(string? returnUrl,CancellationToken ct)
    {
        var input=new BudgetInputModel {ReturnUrl=Back(returnUrl)};
        foreach(var field in BudgetDraftRules.HeaderFields)input.Draft.Revision[field.Name]=null;
        var today = Today;
        input.Draft.FechaSolicitud = today.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        input.Draft.Revision["FechaEmision"]=input.Draft.FechaSolicitud;input.Draft.Revision["CodigoMoneda"]="PEN";input.Draft.Revision["CodigoTipoIGV"]="SIN_IGV";
        var defaults=await repository.DefaultsAsync(Actor,today,null,null,ct);
        if(defaults.TryGetProperty("Empresa",out var company)&&company.ValueKind==JsonValueKind.Object)
        {
            input.Draft.Revision["Consideraciones"] = BudgetRecord.Text(company, "ConsideracionesPresupuesto");
            input.Draft.Revision["Firmante"] = BudgetRecord.Text(company, "NombreFirmante");
            input.Draft.Revision["CargoFirmante"] = BudgetRecord.Text(company, "CargoFirmante");
        }
        if(defaults.TryGetProperty("Firmas",out var signatures))
            input.Draft.Revision["FirmaId"]=signatures.EnumerateArray().FirstOrDefault(item=>item.GetProperty("Predeterminada").GetBoolean()).ValueKind==JsonValueKind.Object
                ? signatures.EnumerateArray().First(item=>item.GetProperty("Predeterminada").GetBoolean()).GetProperty("FirmaId").ToString() : null;
        return View("Form",new BudgetFormModel(input,null,defaults,false,CanEdit,"Sin seleccionar","Sin seleccionar"));
    }

    [HttpGet("{id:long}")]
    public Task<IActionResult> Details(long id,long? revisionId,string? returnUrl,int auditPage=1,CancellationToken ct=default)=>Read(id,revisionId,returnUrl,true,false,auditPage,ct);
    [HttpGet("{id:long}/Editar")]
    [Authorize(Policy="perm:PRESUPUESTOS.MODIFICAR")]
    public Task<IActionResult> Edit(long id,long? revisionId,string? returnUrl,CancellationToken ct)=>Read(id,revisionId,returnUrl,false,false,1,ct);
    [HttpPost("{id:long}/Firma")]
    public async Task<IActionResult> SelectSignature(long id,long revisionId,long signatureId,string? version,string? returnUrl,CancellationToken ct)
    {
        if(!CanEdit)return Forbid();
        try
        {
            byte[] bytes;
            try {bytes=Convert.FromBase64String(version??"");}catch(FormatException){return BadRequest("Vuelve a abrir el presupuesto.");}
            if(bytes.Length!=8||signatureId<=0)return BadRequest("Selecciona una firma activa.");
            await repository.SetSignatureAsync(Actor,id,revisionId,bytes,signatureId,ct);
        }
        catch(MaintenanceException error){TempData["Notice"]=error.Message;}
        return RedirectToAction(nameof(Details),new{id,revisionId,returnUrl=Back(returnUrl)});
    }

    [HttpGet("{id:long}/NuevaRevision")]
    [Authorize(Policy="perm:PRESUPUESTOS.MODIFICAR")]
    public Task<IActionResult> NewRevision(long id,long revisionId,string? returnUrl,CancellationToken ct)=>Read(id,revisionId,returnUrl,false,true,1,ct);
    private async Task<IActionResult> Read(long id,long? revisionId,string? returnUrl,bool readOnly,bool newRevision,int auditPage,CancellationToken ct)
    {
        if(id<=0||revisionId<=0||auditPage is <1 or >100000000)return BadRequest();
        var record=await repository.GetAsync(Actor,id,revisionId,auditPage,ct);if(record is null)return NotFound();
        var revision=record.Revision;var state=BudgetRecord.Text(revision,"Estado");
        var latest=record.Data.GetProperty("Revisiones").EnumerateArray().First().GetProperty("RevisionId").GetInt64()==revision.GetProperty("RevisionId").GetInt64();
        var hasOrder=record.Data.GetProperty("OrdenCompraId").ValueKind!=JsonValueKind.Null;
        if(!readOnly&&(!latest||hasOrder||newRevision&&(state is "BORRADOR" or "CANCELADO")||!newRevision&&state is not ("BORRADOR" or "OBSERVADO")))return BadRequest("Abre la última revisión disponible para esta acción.");
        var input=FromRecord(record);input.ReturnUrl=Back(returnUrl);input.NewRevision=newRevision;
        var defaults=await repository.DefaultsAsync(Actor,Date(input.Draft.Revision["FechaEmision"],out var date)?date:Today,input.Draft.ClienteId,input.Draft.TiendaId,ct);
        return View("Form",new BudgetFormModel(input,record,defaults,readOnly,CanEdit&&latest&&!hasOrder,BudgetRecord.Text(revision,"ClienteNombre"),BudgetRecord.Text(revision,"TiendaNombre"),auditPage));
    }
    [NonAction]
    public static BudgetInputModel FromRecord(BudgetRecord record)
    {
        var revision=record.Revision;
        var input=new BudgetInputModel {Id=record.Data.GetProperty("PresupuestoId").GetInt64(),RevisionId=revision.GetProperty("RevisionId").GetInt64(),HeaderVersion=record.Text("VersionFila"),RevisionVersion=BudgetRecord.Text(revision,"VersionFila")};
        input.Draft.ClienteId=record.Data.GetProperty("ClienteId").GetInt64();input.Draft.TiendaId=record.Data.GetProperty("TiendaId").GetInt64();
        input.Draft.TipoAtencion=record.Text("TipoAtencion");input.Draft.Descripcion=BudgetRecord.Text(revision,"DescripcionTrabajo");
        if(string.IsNullOrEmpty(input.Draft.Descripcion))input.Draft.Descripcion=record.Text("Descripcion");
        input.Draft.FechaSolicitud=record.Text("FechaSolicitud") is {Length:>=10} requested?requested[..10]:null;
        foreach(var field in BudgetDraftRules.HeaderFields)input.Draft.Revision[field.Name]=BudgetRecord.Text(revision,field.Name);
        var signatureSnapshot=BudgetRecord.Text(revision,"EmpresaSnapshotJson");
        if(!string.IsNullOrWhiteSpace(signatureSnapshot))
        {
            using var snapshot=JsonDocument.Parse(signatureSnapshot);
            if(snapshot.RootElement.TryGetProperty("FirmaId",out var signatureId))
                input.Draft.Revision["FirmaId"]=signatureId.ToString();
        }
        foreach(var line in record.Data.GetProperty("Partidas").EnumerateArray())
        {
            long? Id(string name)=>line.GetProperty(name).ValueKind==JsonValueKind.Null?null:line.GetProperty(name).GetInt64();
            string Text(string name)=>BudgetRecord.Text(line,name);
            input.Draft.Partidas.Add(new() {PartidaId=Id("PartidaId"),PartidaTarifarioId=Id("PartidaTarifarioId"),MaterialId=Id("MaterialId"),OrigenPrecio=Text("OrigenPrecio"),Grupo=Text("Grupo"),Posicion=Text("Posicion"),CodigoInterno=Text("CodigoInterno"),CodigoMaterialSAP=Text("CodigoMaterialSAP"),CentroSAPFICO=Text("CentroSAPFICO"),NumeroNecesidad=Text("NumeroNecesidad"),TipoServicio=Text("TipoServicio"),Descripcion=Text("Descripcion"),Unidad=Text("Unidad"),
                Cantidad=line.GetProperty("Cantidad").GetDecimal().ToString("0.00",CultureInfo.InvariantCulture),PrecioManual=line.GetProperty("PrecioOrigen").ValueKind==JsonValueKind.Null?null:line.GetProperty("PrecioOrigen").GetDecimal().ToString("0.00",CultureInfo.InvariantCulture),CodigoMonedaOrigen=Text("CodigoMonedaOrigen"),CodigoTipoIGVOrigen=Text("CodigoTipoIGVOrigen"),MotivoPrecioManual=Text("MotivoPrecioManual"),ZonasTexto=Text("ZonasTexto")});
        }
        var appliedRate=revision.GetProperty("TasaIGVAplicada").GetDecimal();
        foreach(var line in input.Draft.Partidas)
        {
            if(decimal.TryParse(line.PrecioManual,NumberStyles.Number,CultureInfo.InvariantCulture,out var price)&&line.CodigoTipoIGVOrigen=="CON_IGV")line.PrecioManual=BudgetAmounts.Round(price/(1+appliedRate)).ToString("0.00",CultureInfo.InvariantCulture);
            line.CodigoTipoIGVOrigen="SIN_IGV";line.OrigenPrecio="MANUAL";line.MotivoPrecioManual="Precio neto del detalle del presupuesto";
        }
        input.Draft.Revision["CodigoTipoIGV"]="SIN_IGV";
        return input;
    }

    [HttpPost("Guardar")]
    [RequestFormLimits(ValueCountLimit=20000)]
    public async Task<IActionResult> Save(BudgetInputModel input,CancellationToken ct)
    {
        if (!Has(input.Id.HasValue ? "PRESUPUESTOS.MODIFICAR" : "PRESUPUESTOS.CREAR")) return Forbid();
        if(input.Draft.DetalleNeto)input.Draft.RevalorizarMoneda=true;
        input.ReturnUrl=Back(input.ReturnUrl);BudgetVersion? original=null;
        try {original=input.Original();}catch(FormatException){ModelState.AddModelError("","Vuelve a abrir el registro; falta su versión original.");}
        foreach(var issue in BudgetDraftRules.Validate(input.Draft))ModelState.AddModelError("Draft."+issue.Field,issue.Message);
        if (!input.Id.HasValue && input.Draft.TipoAtencion == "EMERGENCIA" &&
            string.IsNullOrWhiteSpace(input.Draft.Revision.GetValueOrDefault("FechaEjecucion")))
            ModelState.AddModelError("Draft.Revision[FechaEjecucion]", "Indica la fecha en que se ejecutó el trabajo de emergencia.");
        if(input.NewRevision&&original is null)ModelState.AddModelError("","Selecciona la revisión de origen.");
        if(ModelState.IsValid)
        {
            try
            {
                var saved=await repository.SaveAsync(Actor,BudgetDraftRules.Payload(input.Draft),original,input.NewRevision,ct);
                TempData["SuccessMessage"]="Presupuesto guardado. Los importes se calcularon en el servidor.";
                return RedirectToAction(nameof(Details),new {id=saved.BudgetId,revisionId=saved.RevisionId,returnUrl=input.ReturnUrl});
            }
            catch(MaintenanceException error){ModelState.AddModelError("",error.Message);}
        }
        var defaults=await repository.DefaultsAsync(Actor,Date(input.Draft.Revision.GetValueOrDefault("FechaEmision"),out var date)?date:Today,input.Draft.ClienteId,null,ct);
        return View("Form",new BudgetFormModel(input,null,defaults,false,CanEdit,"Cliente "+input.Draft.ClienteId,"Tienda "+input.Draft.TiendaId));
    }

    [HttpGet("Tarifario")]
    public async Task<IActionResult> Tariffs(long clientId,string? date,string currency,string? search,int page=1,CancellationToken ct=default,long? materialId=null,long? tariffLineId=null)
    {
        if(materialId<=0||tariffLineId<=0||clientId<0||!Date(date,out var emission)||currency is not ("PEN" or "USD")||search?.Length>200||page is <1 or >100000000)return BadRequest();
        return Json(await repository.TariffsAsync(Actor,clientId,emission,currency,search,page,ct,materialId,tariffLineId));
    }
    [HttpPost("Calcular")]
    [RequestFormLimits(ValueCountLimit=20000)]
    public async Task<IActionResult> Calculate(BudgetInputModel input,CancellationToken ct)
    {
        if (!Has(input.Id.HasValue ? "PRESUPUESTOS.MODIFICAR" : "PRESUPUESTOS.CREAR")) return Forbid();
        if(input.Draft.Partidas.Count>500||!Date(input.Draft.Revision.GetValueOrDefault("FechaEmision"),out var date))return BadRequest();
        var defaults=await repository.DefaultsAsync(Actor,date,input.Draft.ClienteId,null,ct);
        decimal? rate=defaults.TryGetProperty("Tasa",out var tax)&&tax.ValueKind==JsonValueKind.Object?tax.GetProperty("Valor").GetDecimal():null;
        if(!input.NewRevision&&input.Id is >0&&input.RevisionId is >0)
        {
            var record=await repository.GetAsync(Actor,input.Id.Value,input.RevisionId,1,ct);
            if(record is null)return NotFound();
            if(BudgetRecord.Text(record.Revision,"FechaEmision")==date.ToString("yyyy-MM-dd"))rate=record.Revision.GetProperty("TasaIGVAplicada").GetDecimal();
        }
        if(rate is null)return BadRequest("No hay tasa IGV para la fecha elegida.");
        var lines=new List<BudgetLineAmounts>();
        try
        {
            foreach(var line in input.Draft.Partidas)
            {
                if(!BudgetDraftRules.Number(line.Cantidad,out var quantity))return BadRequest();
                decimal? price=null;
                if(!string.IsNullOrEmpty(line.PrecioManual))
                { if(!BudgetDraftRules.Number(line.PrecioManual,out var parsed))return BadRequest("Revisa los precios: hasta dos decimales.");price=parsed; }
                lines.Add(BudgetAmounts.Calculate(quantity,price,line.CodigoMonedaOrigen,line.CodigoTipoIGVOrigen,input.Draft.Revision.GetValueOrDefault("CodigoMoneda")??"",input.Draft.Revision.GetValueOrDefault("CodigoTipoIGV")??"",rate.Value));
            }
            return Json(new {lines,totals=BudgetAmounts.Sum(lines),rate});
        }
        catch(ArgumentException error){return BadRequest(error.Message);}
    }
    [HttpGet("DatosIniciales")]
    public async Task<IActionResult> Defaults(string? date,long? clientId,long? storeId,CancellationToken ct)
    {
        if(!Date(date,out var emission)||clientId<=0||storeId<=0)return BadRequest();
        return Json(await repository.DefaultsAsync(Actor,emission,clientId,storeId,ct));
    }
    private bool CanCorrect(string operation) =>
        operation is BudgetCorrection.ChangeType or BudgetCorrection.Delete && Has("PRESUPUESTOS." + operation);

    [HttpGet("{id:long}/Corregir/{operation}")]
    [ResponseCache(NoStore = true, Location = ResponseCacheLocation.None)]
    public async Task<IActionResult> Correction(long id, string operation, string? returnUrl, CancellationToken ct)
    {
        if (!CanCorrect(operation)) return Forbid();
        var record = await repository.GetAsync(Actor, id, null, 1, ct);
        if (record is null) return NotFound();
        if (!BudgetCorrection.Allows(record, operation))
            return Conflict("El presupuesto ya no admite esta acción. Vuelve a consultarlo.");
        return PartialView("_Correction", new BudgetCorrection(record, operation, Back(returnUrl)));
    }

    [HttpPost("{id:long}/Corregir/{operation}")]
    public async Task<IActionResult> Correct(long id, string operation, long revisionId, string? headerVersion,
        string? revisionVersion, bool? releaseNumber, string? nextNumber, string? executionDate,
        string? reason, string? returnUrl, CancellationToken ct)
    {
        if (!CanCorrect(operation)) return Forbid();
        reason = reason?.Trim();
        if (string.IsNullOrWhiteSpace(reason) || reason.Length > 1000)
            return BadRequest("Indica el motivo de la operación (hasta 1000 caracteres).");
        var record = await repository.GetAsync(Actor, id, null, 1, ct);
        if (record is null) return NotFound();
        if (!BudgetCorrection.Allows(record, operation) || revisionId != record.Revision.GetProperty("RevisionId").GetInt64()
            || headerVersion != record.Text("VersionFila") || revisionVersion != BudgetRecord.Text(record.Revision, "VersionFila"))
            return Conflict("El presupuesto cambió. Vuelve a consultarlo.");
        var correction = new BudgetCorrection(record, operation, Back(returnUrl));
        if (releaseNumber != correction.ReleaseNumber || nextNumber != correction.NextNumber)
            return Conflict("Cambió el correlativo. Vuelve a abrir la confirmación para revisar los números.");
        DateOnly? date = null;
        if (!correction.IsDelete && !correction.IsEmergency)
        {
            if (!Date(executionDate, out var entered)) return BadRequest("Indica la fecha de ejecución de la emergencia.");
            date = entered;
        }

        var original = new BudgetVersion(id, revisionId, record.Text("NumeroInterno"), record.Revision.GetProperty("NumeroRevision").GetInt32(),
            Convert.FromBase64String(headerVersion), Convert.FromBase64String(revisionVersion));
        try
        {
            await repository.CorrectAsync(Actor, original, operation, reason, correction.ReleaseNumber, correction.NextNumber, date, ct);
        }
        catch (MaintenanceException error) { return Conflict(error.Message); }

        TempData["SuccessMessage"] = correction.IsDelete
            ? $"Se eliminó el presupuesto {original.Number}."
            : $"Se cambió el tipo de atención de {original.Number}. El nuevo número es {correction.NextNumber}.";
        return Json(new { redirect = correction.IsDelete ? correction.ReturnUrl :
            Url.Action(nameof(Details), new { id, revisionId, returnUrl = correction.ReturnUrl }) });
    }

    [HttpGet("{id:long}/Estado")]
    [Authorize(Policy="perm:PRESUPUESTOS.CAMBIAR_ESTADO")]
    public async Task<IActionResult> StateForm(long id,string? returnUrl,CancellationToken ct)
    {
        if(id<=0)return BadRequest();
        var record=await repository.GetAsync(Actor,id,null,1,ct);if(record is null)return NotFound();
        var current = BudgetStates.Current(record);
        var next = BudgetStates.Next(current, !string.IsNullOrWhiteSpace(record.Text("GuiaId")));
        if (next is null) return Conflict("El estado del presupuesto se actualiza con sus documentos.");
        var input = FromRecord(record);
        return PartialView("_State", new BudgetStateModel(new BudgetStateInput
        {
            Id = id, RevisionId = input.RevisionId!.Value, HeaderVersion = input.HeaderVersion,
            RevisionVersion = input.RevisionVersion, ReturnUrl = Back(returnUrl), NewState = next
        }, record.Text("NumeroInterno"), current));
    }
    [HttpPost("Estado")]
    [Authorize(Policy="perm:PRESUPUESTOS.CAMBIAR_ESTADO")]
    public async Task<IActionResult> State(BudgetStateInput input,CancellationToken ct)
    {
        if (input.NewState is not ("ENVIADO" or "CANCELADO")) return BadRequest("Acción no válida.");
        if (!Date(input.EventDate, out var eventDate))
            return BadRequest(input.NewState == "ENVIADO" ? "Indica la fecha de envío." : "Indica la fecha en que se declaró No Ganada.");
        TimeOnly? sentTime = null;
        if (input.NewState == "ENVIADO")
        {
            if (!TimeOnly.TryParseExact(input.SendTime,"HH:mm",CultureInfo.InvariantCulture,DateTimeStyles.None,out var time))
                return BadRequest("Indica la hora de envío.");
            sentTime = time;
        }
        var responsible = User.Identity?.Name ?? Actor;
        var reason = input.Reason?.Trim();
        if (reason is { Length: > 2000 })
            return BadRequest("La observación del cambio de estado admite hasta 2000 caracteres.");
        BudgetVersion? original;
        try {original=new BudgetInputModel {Id=input.Id,RevisionId=input.RevisionId,HeaderVersion=input.HeaderVersion,RevisionVersion=input.RevisionVersion}.Original();}
        catch(FormatException){return BadRequest("Vuelve a abrir la revisión.");}
        if(original is null)return BadRequest();
        try {await repository.ChangeStateAsync(Actor,original,input.NewState,eventDate,responsible,string.IsNullOrEmpty(reason) ? null : reason,ct,sentTime);TempData["SuccessMessage"]="Cambio de estado registrado.";}
        catch(MaintenanceException error){if(Request.Headers["X-Requested-With"]=="XMLHttpRequest")return Conflict(error.Message);TempData["Notice"]=error.Message;}
        if(Request.Headers["X-Requested-With"]=="XMLHttpRequest")return Json(new {redirect=Back(input.ReturnUrl)});
        return RedirectToAction(nameof(Details),new {id=input.Id,revisionId=input.RevisionId,returnUrl=Back(input.ReturnUrl)});
    }
    private IReadOnlyList<GridAction> DocumentActions(BudgetListItem row,string returnUrl)
    {
        var actions=new List<GridAction>();
        if(Has("PRESUPUESTOS.CAMBIAR_ESTADO")&&BudgetStates.Next(row.State, row.GuideId.HasValue) is string next)
            actions.Add(new("Marcar como "+BudgetStates.Label(next),Url.Action(nameof(StateForm),new {id=row.BudgetId,returnUrl})!,true));
        foreach(var (kind,permission,label) in new[]{("guias","GUIAS","Guía"),("oc-cliente","OC_CLIENTE","OC del cliente"),("ejecucion","EJECUCION","Ejecución")})
        {
            if(!User.HasClaim(AccessService.PermissionClaim,permission+".CONSULTAR"))continue;
            var documentId=kind switch{"guias"=>row.GuideId,"oc-cliente"=>row.PurchaseOrderId,"ejecucion"=>row.ExecutionId,_=>null};
            if(documentId.HasValue&&User.HasClaim(AccessService.PermissionClaim,permission+".MODIFICAR"))
                actions.Add(new(label,Url.Action("Edit","Followup",new{kind,id=documentId.Value,returnUrl,popup=true})!,true,true));
            else if(documentId.HasValue)
                actions.Add(new(label,Url.Action("Details","Followup",new{kind,id=documentId.Value,returnUrl,popup=true})!,true,true));
            else if(Has(permission+".CREAR") && row.State!="CANCELADO" &&
                (kind switch
                {
                    "ejecucion" => BudgetStates.CanRegisterExecution(row.State),
                    "guias" => row.State is "BORRADOR" or "ENVIADO" or "APROBADO" or "LISTA_FACTURAR",
                    _ => row.State is "ENVIADO" or "APROBADO" or "LISTA_FACTURAR"
                }))
                actions.Add(new(label,Url.Action("Register","Followup",new{kind,parentId=row.BudgetId,returnUrl,popup=true})!,true));
        }
        return actions;
    }}
