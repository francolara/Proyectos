using System.Text.Json;
using GestionServicios.Application.Billing;

public sealed class TestCommercialDocumentRepository : ICommercialDocumentRepository, IFactoringRepository, ICollectionRepository
{
    public IReadOnlyList<long> LinkedIds { get; private set; } = [];
    public FactoringLot? SavedFactoring { get; private set; }
    public bool WithoutFactoring { get; private set; }
    public bool? HasFactoring { get; private set; }
    public CollectionOperation? SavedCollection { get; private set; }

    public Task<JsonElement> ReadCollectionsAsync(string actor, CollectionFilter filter, CancellationToken ct,
        long? invoiceId = null, IReadOnlyList<long>? selection = null, long? operationId = null)
    {
        var invoiceCount = filter.Search == "prueba-paginacion" ? 42 : 3;
        var invoices = Enumerable.Range(1, invoiceCount).Select(id => (long)id).Select(id => new
        {
            ComprobanteId = id, Factura = $"F001-{id}", ClienteId = 1, Cliente = "Cliente de cobranza",
            Fecha = "2026-11-10", FechaVencimiento = "2026-11-30", Moneda = "PEN", Importe = 100m,
            DetraccionDocumento = 0m, NotaCreditoAplicada = 0m, Cobrado = id == 3 ? 100m : 0m,
            Saldo = id == 3 ? 0m : 100m, Estado = id == 3 ? "CANCELADA" : "PENDIENTE",
            Medio = id == 3 ? "FACTORING" : null, EstadoFactoring = id == 3 ? "CERRADO" : null,
            AplicadoFactoring = id == 3 ? 100m : 0m, PuedeCobrar = id != 3
        }).Where(row => (invoiceId is null || row.ComprobanteId == invoiceId) &&
            (selection is null || selection.Contains(row.ComprobanteId)) &&
            (filter.Status is null || filter.Status == row.Estado) && (filter.Method is null || filter.Method == row.Medio)).ToArray();
        return Task.FromResult(JsonSerializer.SerializeToElement(new
        {
            Total = invoices.Length, Facturas = invoices.Skip((filter.Page - 1) * 20).Take(20),
            Movimientos = Array.Empty<object>(),
            Operacion = operationId == 1 && SavedCollection is { } operation ? new
            {
                CobranzaId = 1, Fecha = operation.Date, Medio = operation.Method, Referencia = operation.Reference, Moneda = "PEN",
                Usuario = "Operador", Aplicaciones = operation.Invoices.Select(item => new
                {
                    item.ComprobanteId, Factura = $"F001-{item.ComprobanteId}", Cliente = "Cliente de cobranza", item.Importe
                })
            } : null,
            Factoring = invoiceId == 3 ? new { LoteId = 1, Financiera = "Financiera de prueba", Estado = "CERRADO",
                FechaDesembolso = "2026-11-11", Referencia = "OP-FACTOR", ImporteDesembolsado = 90m } : null
        }));
    }

    public Task<long> SaveCollectionAsync(string actor, CollectionOperation operation, CancellationToken ct)
    {
        SavedCollection = operation;
        return Task.FromResult(1L);
    }

    private string factoringStatus = "REGISTRADO";
    public long? LinkedOrderId { get; private set; }
    public long? SavedDocumentId { get; private set; }
    public CommercialDocument? Saved { get; private set; }
    public Task<JsonElement> ReadAsync(string actor, bool sales, long? id, DateOnly? from, DateOnly? to,
        string? type, string? search, int page, long? clientId, long? budgetId, CancellationToken ct, bool withoutFactoring = false, bool? hasFactoring = null,
        IReadOnlyList<string>? materialCodes = null, bool orderLookup = false, bool invoiceLookup = false)
    {
        WithoutFactoring = withoutFactoring;
        HasFactoring = hasFactoring;
        if (search == "prueba-reporte" && id is null && from.HasValue && to.HasValue)
        {
            var rows = Enumerable.Range(1, 21).Skip((page - 1) * 20).Take(20).Select(number => new
            {
                ComprobanteId = (long)number, Tipo = type ?? "01", Serie = "FQA1", Numero = number.ToString(),
                Fecha = "2026-11-10", FechaVencimiento = "2026-12-10", NombreTercero = "Tercero de prueba",
                DocumentoTercero = "20600000001", FormaPago = "Credito", Moneda = number == 21 ? "USD" : "PEN",
                MonedaDetraccion = "PEN", Importe = 118m, ImporteDetraccion = 12m, DetraccionDocumento = 12m,
                Detraido = 5m, Pagado = 10m, EstadoSunat = "PENDIENTE",
                LoteId = hasFactoring == true ? 1L : (long?)null, FactoringFechaDesembolso = hasFactoring == true ? "2026-11-12" : null,
                NumeroOCCliente = "OC-QA", NumeroConfirmacion = "CONF-QA", PresupuestosVinculados = "PPTO-QA",
                TrabajosVinculados = "Trabajo vinculado QA", TotalFilas = 21
            });
            return Task.FromResult(JsonSerializer.SerializeToElement(new { RucHYT = "20100000001", Filas = rows }));
        }
        var doc = new
        {
            MotivoEliminacion=DeletionBlocked?"Tiene pagos registrados.":null,ComprobanteId=1L,VersionEdicion="0x0000000000000001",Tipo="01",Serie="F001",Numero="123",Fecha="2026-11-10",FechaVencimiento="2026-11-10",Moneda="PEN",RucHYT="20100000001",
            DocumentoTercero="20600000001",NombreTercero="Tercero de prueba",ClienteId=1L,ProveedorId=1L,FormaPago="Contado",Importe=118m,
            ImporteDetraccion=12m,MonedaDetraccion="PEN",EstadoSunat="PENDIENTE",Importado=true,
            Detalle=new[]{new CommercialLine("A","Producto de prueba","NIU",1,100,100)},
            Pagos=Array.Empty<object>(),Presupuestos=Array.Empty<object>(),Costos=Array.Empty<object>()
        };
        return Task.FromResult(JsonSerializer.SerializeToElement(new
        {
            DetraccionMaterial=materialCodes?.Contains("ITEM-A") == true ? new{Codigo="022",Porcentaje=12m} : null,
            SeriesComprobante=new[]{new{Tipo="01",Serie="F001"},new{Tipo="01",Serie="F002"},new{Tipo="03",Serie="B001"},new{Tipo="07",Serie="FC01"}},
            CatalogoDetracciones=new[]{new{Codigo="022",Nombre="Comisión mercantil",Porcentaje=12m}},
            RucHYT="20100000001",TasaIgv=0.18m,Documento=id.HasValue?doc:null,Filas=new[]{new{MotivoEliminacion=DeletionBlocked?"Tiene pagos registrados.":null,ComprobanteId=1L,Tipo="01",Serie="F001",Numero="123",Fecha="2026-11-10",NombreTercero="Tercero de prueba",Moneda="PEN",MonedaDetraccion="PEN",Importe=118m,ImporteDetraccion=12m,Detraido=0m,Pagado=0m,EstadoSunat="PENDIENTE",LoteId=hasFactoring == true ? 1L : (long?)null,
                FactoringFechaDesembolso=hasFactoring == true ? "2026-11-12" : null,TotalFilas=21}},
            Cliente=clientId.HasValue?new{ClienteId=1,DocumentoTercero="20600000001",NombreTercero="Tercero de prueba"}:null,
            FacturasNotaCredito=invoiceLookup && clientId == 1 && search is null or "" or "F001" ?
                new[]{new{Referencia="F001-123",Fecha="2026-11-10",Moneda="PEN",Importe=118m}} : [],
            MotivosNotaCredito=new[]{new{Codigo="01",Descripcion="Anulación de la operación"}},
            OpcionesUnidad=new[]{new{Codigo="UND",Descripcion="Unidad",CodigoSunat="NIU"}},
            OpcionesOrdenCompra=orderLookup ? new[]{new{OrdenCompraId=1L,NumeroOCCliente="OC-QA",NumeroPresupuesto="202611000002",NumeroConfirmacion="CONF-QA"}} : [],
            OpcionesCliente=Array.Empty<object>(),OpcionesProveedor=Array.Empty<object>(),
            OpcionesPresupuesto=new[]{new{PresupuestoId=2L,OrdenCompraId=1L,NumeroOCCliente="OC-QA",NumeroPresupuesto="202611000002",Descripcion="Trabajo",CodigoMoneda="PEN",Total=100m}},
            OpcionesCosto=new[]{new{CostoProveedorId=2L,NumeroPresupuesto="202611000002",Descripcion="Trabajo uno",Importe=50m},
                new{CostoProveedorId=3L,NumeroPresupuesto="202611000003",Descripcion="Trabajo dos",Importe=40m}}
                .Where(row => string.IsNullOrEmpty(search) || row.NumeroPresupuesto.Contains(search) ||
                    row.Descripcion.Contains(search, StringComparison.OrdinalIgnoreCase)).ToArray(),
            OpcionesCostoPresupuesto=Array.Empty<object>()
        }));
    }
    public Task<JsonElement> ReadFactoringAsync(string actor,long? id,DateOnly? from,DateOnly? to,string? search,int page,bool eligible,CancellationToken ct,string? status = null)
    {
        var invoices = new[]{new{ComprobanteId=1L,Serie="F001",Numero="123",Fecha="2026-11-10",
            FechaVencimiento="2026-12-10",NombreTercero="Cliente de prueba",DocumentoTercero="20600000001",Moneda="PEN",Importe=118m}};
        return Task.FromResult(JsonSerializer.SerializeToElement(new
        {
            Lotes = search == "prueba-reporte" && !eligible && (status is null or "ACEPTADO")
                ? new object[] { new { LoteId = 8L, Financiera = "Financiera de prueba", FechaNegociacion = "2026-11-10",
                    Porcentaje = 3.125m, Moneda = "PEN", Referencia = "REF-QA", Estado = "ACEPTADO", Cantidad = 2, Importe = 236m, TotalFilas = 1 } }
                : [],
            Facturas=invoices, Financieras=new[]{new{Nombre="Financiera de prueba"}},
            Lote=id.HasValue?new{LoteId=id.Value,Financiera="Financiera de prueba",FechaNegociacion="2026-11-10",
                Porcentaje=3.125m,Moneda="PEN",Estado=factoringStatus,Facturas=invoices}:null
        }));
    }
    public Task<long> SaveFactoringAsync(string actor,FactoringLot lot,CancellationToken ct)
    { SavedFactoring=lot;return Task.FromResult(1L); }

    public Task ChangeFactoringStatusAsync(string actor, long id, string status, CancellationToken ct,
        decimal? deposited = null, DateOnly? depositedOn = null)
    {
        factoringStatus = status;
        return Task.CompletedTask;
    }

    public Task<long> SaveAsync(string actor,bool sales,CommercialDocument document,long? id,CancellationToken ct)
    { Saved=document;SavedDocumentId=id;return Task.FromResult(id??1L); }
    public bool DeletionBlocked {get;set;}
    public long? DeletedId {get;private set;}
    public Task DeleteAsync(string actor,bool sales,long id,string version,CancellationToken ct)
    {
        DeletedId=id;
        return Task.CompletedTask;
    }
    public Task ImportBatchAsync(string actor,bool sales,IReadOnlyList<(string File,CommercialDocument Document)> files,CancellationToken ct)
    { Saved=files.Last().Document;return Task.CompletedTask; }
    public Task LinkAsync(string actor,bool sales,long id,IReadOnlyList<long> ids,long? budgetId,string? description,decimal? amount,CancellationToken ct,Guid? operationId=null)
        { LinkedIds=ids; return Task.CompletedTask; }
    public Task LinkOrderAsync(string actor, long id, long? orderId, CancellationToken ct)
    { LinkedOrderId = orderId; return Task.CompletedTask; }
    public Task<JsonElement> ReadWithholdingsAsync(string actor,string state,string? supplier,string? search,int page,CancellationToken ct, bool includeAccount = false)
        => Task.FromResult(JsonSerializer.SerializeToElement(new[]{new{ComprobanteId=1L,Serie="F001",Numero="123",
            Fecha="2026-11-10",NombreTercero="Proveedor de prueba",DocumentoTercero="20600000001",ImporteDetraccion=12m,MonedaDetraccion="PEN",
            NombreDetraccion="Servicios de prueba",PorcentajeDetraccion=4m,Pagado=0m,Saldo=12m,TotalFilas=1,
            CuentaDetracciones=includeAccount?"00012345678":null}}));
    public Task PayAsync(string actor,long id,bool withholding,DateOnly date,decimal amount,string reference,CancellationToken ct)
        => Task.CompletedTask;
}
