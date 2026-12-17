using GestionServicios.Application.Security;
using GestionServicios.Application.Payroll;
using GestionServicios.Infrastructure.Payroll;
using GestionServicios.Infrastructure.Security;
using System.Data;
using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.Data.SqlClient;

// Firma: FRANCO LARA - 03/11/2026 | Pruebas SQL aisladas de presupuestos, impresiones, documentos, archivos, estados, regularización, historial y reversión por fallo de auditoría.
// Firma: FRANCO LARA - 09/11/2026 | Verifica Planillas, pagos concurrentes y reaplicación del paquete incremental.

if (!args.Contains("--run-local-sql"))
{
    Console.WriteLine("Usa --run-local-sql para pruebas aisladas en localhost\\SQLEXPRESS.");
    return;
}
var directory = new DirectoryInfo(AppContext.BaseDirectory);
while (directory is not null && !File.Exists(Path.Combine(directory.FullName, "SistemaWebHYT.slnx"))) directory = directory.Parent;
var project = directory!.FullName;
var sources = Path.GetFullPath(Path.Combine(project, "../../Basededatos/Dbsishyt"));
var testDatabase = "SistemaWebHYT_Test_" + Guid.NewGuid().ToString("N");
const string localConnection = "Server=localhost\\SQLEXPRESS;Integrated Security=True;Encrypt=True;TrustServerCertificate=True;Pooling=False;Connect Timeout=10;";
const string actor = "sql-test-editor";
string[] proceduresRequiringIndexOptions = [
    "spu_ComprobanteHYT_Guardar", "spu_ComprobanteHYT_Eliminar", "spu_Facturado_Guardar",
    "spu_MantTarifario_Guardar", "spu_MaterialTarifa_Guardar", "spu_SeguimientoCONFIRMACION_Guardar"
];
var checks = 0;
void Check(bool condition, string description)
{
    if (!condition) throw new InvalidOperationException(description);
    checks++; Console.WriteLine("OK SQL: " + description);
}
async Task Execute(SqlConnection connection, string text)
{
    await using var command = new SqlCommand(text, connection) { CommandTimeout = 60 };
    await command.ExecuteNonQueryAsync();
}
async Task<object?> Scalar(SqlConnection connection, string text)
{
    await using var command = new SqlCommand(text, connection);
    return await command.ExecuteScalarAsync();
}
async Task ExpectFailure(Func<Task> action, string message, string description)
{
    try { await action(); }
    catch (SqlException error) when (error.Message.Contains(message, StringComparison.Ordinal)) { Check(true, description); return; }
    throw new InvalidOperationException("No se rechazó: " + description);
}
async Task ExpectDomainFailure(Func<Task> action,string message,string description)
{
    try{await action();}
    catch(GestionServicios.Application.Maintenance.MaintenanceException error)when(error.Message.Contains(message,StringComparison.Ordinal)){Check(true,description);return;}
    throw new InvalidOperationException("No se rechazó: "+description);
}
async Task<BudgetVersion> Save(SqlConnection connection, object payload, BudgetVersion? prior = null, bool newRevision = false)
{
    await using var command = new SqlCommand("dbo.spu_Presupuesto_Guardar", connection) { CommandType = CommandType.StoredProcedure };
    command.Parameters.Add("@UsuarioId", SqlDbType.NVarChar, 128).Value = actor;
    command.Parameters.Add("@CorrelacionId", SqlDbType.UniqueIdentifier).Value = Guid.NewGuid();
    command.Parameters.Add("@Datos", SqlDbType.NVarChar, -1).Value = JsonSerializer.Serialize(payload);
    command.Parameters.Add("@PresupuestoId", SqlDbType.BigInt).Value = (object?)prior?.BudgetId ?? DBNull.Value;
    command.Parameters.Add("@RevisionId", SqlDbType.BigInt).Value = (object?)prior?.RevisionId ?? DBNull.Value;
    command.Parameters.Add("@VersionOriginal", SqlDbType.Binary, 8).Value = (object?)prior?.RevisionVersion ?? DBNull.Value;
    command.Parameters.Add("@VersionPresupuesto", SqlDbType.Binary, 8).Value = (object?)prior?.HeaderVersion ?? DBNull.Value;
    command.Parameters.Add("@NuevaRevision", SqlDbType.Bit).Value = newRevision;
    await using var reader = await command.ExecuteReaderAsync(); await reader.ReadAsync();
    return new(reader.GetInt64(0), reader.GetInt64(1), reader.GetString(2), reader.GetInt32(3), (byte[])reader.GetValue(4), (byte[])reader.GetValue(5));
}
async Task<BudgetVersion> State(SqlConnection connection, BudgetVersion prior, string state,string? reason="Prueba aislada",bool withDate=true)
{
    await using var command = new SqlCommand("dbo.spu_Presupuesto_CambiarEstado", connection) { CommandType = CommandType.StoredProcedure };
    command.Parameters.Add("@UsuarioId", SqlDbType.NVarChar, 128).Value = actor;
    command.Parameters.Add("@CorrelacionId", SqlDbType.UniqueIdentifier).Value = Guid.NewGuid();
    command.Parameters.Add("@PresupuestoId", SqlDbType.BigInt).Value = prior.BudgetId;
    command.Parameters.Add("@RevisionId", SqlDbType.BigInt).Value = prior.RevisionId;
    command.Parameters.Add("@VersionOriginal", SqlDbType.Binary, 8).Value = prior.RevisionVersion;
    command.Parameters.Add("@VersionPresupuesto", SqlDbType.Binary, 8).Value = prior.HeaderVersion;
    command.Parameters.Add("@NuevoEstado", SqlDbType.NVarChar, 20).Value = state;
    command.Parameters.Add("@FechaEvento", SqlDbType.Date).Value = withDate ? new DateTime(2026,11,3) : DBNull.Value;
    command.Parameters.Add("@Responsable", SqlDbType.NVarChar, 150).Value = "Representante de prueba";
    command.Parameters.Add("@Motivo", SqlDbType.NVarChar, 2000).Value = (object?)reason ?? DBNull.Value;
    await using var reader = await command.ExecuteReaderAsync(); await reader.ReadAsync();
    return prior with { HeaderVersion = (byte[])reader.GetValue(2), RevisionVersion = (byte[])reader.GetValue(3) };
}
async Task<long> SaveDocument(SqlConnection connection, string code, long parent, byte[] version, object payload, Guid operation)
{
    if (code is not ("GUIA" or "OC" or "CONFIRMACION" or "EJECUCION")) throw new ArgumentException("Documento no válido.");
    await using var command = new SqlCommand("dbo.spu_Seguimiento" + code + "_Guardar", connection) { CommandType = CommandType.StoredProcedure };
    command.Parameters.Add("@UsuarioId",SqlDbType.NVarChar,128).Value=actor;
    command.Parameters.Add("@CorrelacionId",SqlDbType.UniqueIdentifier).Value=operation;
    command.Parameters.Add("@PadreId",SqlDbType.BigInt).Value=parent;
    command.Parameters.Add("@VersionPadre",SqlDbType.Binary,8).Value=version;
    command.Parameters.Add("@Datos",SqlDbType.NVarChar,-1).Value=JsonSerializer.Serialize(payload);
    return Convert.ToInt64(await command.ExecuteScalarAsync());
}
object Payload(object[] lines, string currency = "PEN", string tax = "SIN_IGV", bool revalue = false, string description = "Trabajo de prueba", long store = 1, string attention = "EMERGENCIA")
    => new { ClienteId = 1, TiendaId = store, TipoAtencion = attention, Descripcion = description, RevalorizarMoneda = revalue,
        Revision = new { FechaEmision = "2026-11-03", CodigoMoneda = currency, CodigoTipoIGV = tax, NumeroCotizacionCliente = "COT-0001A", Consideraciones = "Prueba", Firmante = "Firmante de prueba" }, Partidas = lines };
object Manual(decimal? price = 100, string currency = "PEN", decimal quantity = 2)
    => new { OrigenPrecio = "MANUAL", Descripcion = "Servicio", Unidad = "UND", Cantidad = quantity, PrecioManual = price, CodigoMonedaOrigen = currency, CodigoTipoIGVOrigen = "SIN_IGV", MotivoPrecioManual = "Precio acordado" };
try
{
    await using (var setup = new SqlConnection(localConnection + "Initial Catalog=master;"))
    {
        await setup.OpenAsync();
        await Execute(setup, "SET QUOTED_IDENTIFIER ON; SET ANSI_NULLS ON;");
        using var manifest = JsonDocument.Parse(await File.ReadAllTextAsync(Path.Combine(sources,"manifest.json")));
        var installation=manifest.RootElement.GetProperty("scripts").EnumerateArray().Select(item=>Path.Combine(sources,item.GetString()!)).ToList();
        if(args.Contains("--use-bundles"))
        {
            var bundled=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach(var stage in new[]{5,6,7,8})
            {
                using var stageManifest=JsonDocument.Parse(await File.ReadAllTextAsync(Path.Combine(sources,$"manifest-etapa{stage}.json")));
                foreach(var item in stageManifest.RootElement.GetProperty("scripts").EnumerateArray())bundled.Add(Path.Combine(sources,item.GetString()!));
            }
            installation.RemoveAll(source => bundled.Contains(source) ||
                Path.GetFileName(source) is "spu_Auditoria_Listar.sql" or "spu_Auditoria_Obtener.sql" or "032_PermisosAdministracion.sql");
            var emissionSync = installation.Where(source => Path.GetFileName(source) is
                "spu_Facturado_SincronizarEmision.sql" or "066_SincronizacionFacturadoEmision.sql").ToArray();
            installation.RemoveAll(emissionSync.Contains);
            foreach(var stage in new[]{5,6,7,8})installation.Add(Path.Combine(project,$"entregables/ETAPA_{stage}_HYT.sql"));
            installation.AddRange(emissionSync);
            installation.Add(Path.Combine(project,"entregables/ADMINISTRACION_HYT.sql"));
            Console.WriteLine("Instalación aislada desde paquetes incrementales de etapas 5/6/7/8 y administración.");
        }
        if (args.Contains("--use-payroll-bundle"))
        {
            using var payrollManifest = JsonDocument.Parse(await File.ReadAllTextAsync(Path.Combine(sources, "manifest-planillas.json")));
            var payrollSources = payrollManifest.RootElement.GetProperty("scripts").EnumerateArray()
                .Select(item => Path.Combine(sources, item.GetString()!)).ToHashSet(StringComparer.OrdinalIgnoreCase);
            using var nextManifest = JsonDocument.Parse(await File.ReadAllTextAsync(Path.Combine(sources, "manifest-planillas-etapas34.json")));
            payrollSources.UnionWith(nextManifest.RootElement.GetProperty("scripts").EnumerateArray()
                .Select(item => Path.Combine(sources, item.GetString()!)));
            installation.RemoveAll(payrollSources.Contains);
            var workerUpgrade = new[] { "Tablas/CargoTrabajadorHYT.sql", "Script/037_CargosYSueldoHYT.sql",
                "Script/096_SueldoTotalMensualTrabajadorHYT.sql",
                "StoreProcedure/spu_CargoTrabajadorHYT_Listar.sql", "StoreProcedure/spu_CargoTrabajadorHYT_Guardar.sql",
                "Script/038_PermisosCargosHYT.sql", "Script/039_ConfiguracionPagoTrabajador.sql",
                "StoreProcedure/spu_TrabajadorHYT_Listar.sql",
                "StoreProcedure/spu_TrabajadorHYT_Guardar.sql" }.Select(path => Path.Combine(sources, path)).ToArray();
            var planningStart = installation.FindIndex(path => Path.GetFileName(path) == "PlanPagoHYT.sql");
            var planningUpgrade = installation.Skip(planningStart).ToArray();
            installation.RemoveRange(planningStart, planningUpgrade.Length);
            installation.RemoveAll(workerUpgrade.Contains);
            var catalogUpgrade = new[] { "Tablas/BancoPeruHYT.sql", "Tablas/EntidadPrevisionalHYT.sql",
                "Tablas/PolizaSctrTrabajadorHYT.sql", "Script/041_CatalogosBancosPrevisionHYT.sql",
                "StoreProcedure/spu_CatalogosPlanillasHYT_Consultar.sql", "Script/042_PermisosCatalogosPlanillasHYT.sql",
                "StoreProcedure/spu_ObligacionesHYT_Consultar.sql", "StoreProcedure/spu_PolizaSctrHYT_Guardar.sql"
            }.Select(path => Path.Combine(sources, path)).ToArray();
            installation.RemoveAll(catalogUpgrade.Contains);
            var payrollBundle = Path.Combine(project, "entregables/PLANILLAS_HYT.sql");
            var nextBundle = Path.Combine(project, "entregables/PLANILLAS_ETAPAS_3_4_HYT.sql");
            installation.AddRange([payrollBundle, payrollBundle, nextBundle, nextBundle]);
            var cciMigration = Path.Combine(sources, "Script/043_CuentaInterbancariaHYT.sql");
            installation.Remove(cciMigration);
            installation.Add(cciMigration);
            // Firma: FRANCO LARA - 04/12/2026 | La referencia y el comprobante de pago del proveedor se agregan después de crear ProveedorHYT desde el paquete.
            var supplierReference = Path.Combine(sources, "Script/093_ReferenciaComprobantePagoProveedorHYT.sql");
            installation.Remove(supplierReference);
            installation.Add(supplierReference);
            installation.Add(Path.Combine(sources, "StoreProcedure/spu_ProveedorHYT_Listar.sql"));
            installation.Add(Path.Combine(sources, "StoreProcedure/spu_ProveedorHYT_Guardar.sql"));
            installation.AddRange(workerUpgrade);
            installation.AddRange(planningUpgrade);
            installation.AddRange(catalogUpgrade);
            installation.Add(Path.Combine(sources, "StoreProcedure/spu_CostoProveedor_Listar.sql"));
            installation.Add(Path.Combine(sources, "StoreProcedure/spu_ReportePlanillasHYT_Consultar.sql"));
            Console.WriteLine("Aplicación y reaplicación de los paquetes incrementales de Planillas.");
        }
        // El incremento se puede aplicar sobre una instalación actual sin duplicar permisos ni reiniciar series.
        using var correctionManifest = JsonDocument.Parse(await File.ReadAllTextAsync(Path.Combine(sources,"manifest-correcciones-presupuesto.json")));
        var correctionSources = correctionManifest.RootElement.GetProperty("scripts").EnumerateArray()
            .Select(item => Path.Combine(sources,item.GetString()!)).ToArray();
        if (args.Contains("--use-bundles"))
            installation.RemoveAll(path => Path.GetFileName(path) is "fn_Presupuesto_Correccion.sql" or "spu_Presupuesto_Corregir.sql");
        if (args.Contains("--use-bundles") || args.Contains("--reapply-corrections")) installation.AddRange(correctionSources);
        foreach (var name in installation)
        {
            if (proceduresRequiringIndexOptions.Contains(Path.GetFileNameWithoutExtension(name)))
                await Execute(setup, "SET QUOTED_IDENTIFIER OFF;");
            var text = (await File.ReadAllTextAsync(name)).Replace("SistemaWebHYT", testDatabase, StringComparison.Ordinal);
            foreach (var batch in Regex.Split(text, @"^[ \t]*GO[ \t]*(?:--[^\r\n]*)?\r?$", RegexOptions.Multiline | RegexOptions.IgnoreCase))
                if (!string.IsNullOrWhiteSpace(batch))
                    try { await Execute(setup, batch); } catch (Exception error) { throw new InvalidOperationException("Fuente: " + name, error); }
        }
    }
    await using var connection = new SqlConnection(localConnection + "Initial Catalog=" + testDatabase + ";");
    await connection.OpenAsync();
    var configuredModules = await Scalar(connection, $"""
        SELECT COUNT(1) FROM sys.sql_modules AS modulo
        INNER JOIN sys.procedures AS procedimiento ON procedimiento.object_id=modulo.object_id
        WHERE procedimiento.name IN ({string.Join(",", proceduresRequiringIndexOptions.Select(name => $"'{name}'"))})
            AND modulo.uses_quoted_identifier=1 AND modulo.uses_ansi_nulls=1;
        """);
    Check(Convert.ToInt32(configuredModules)==proceduresRequiringIndexOptions.Length,
        "Los seis procedimientos que escriben en tablas con índices filtrados se instalan con las opciones requeridas");
    await Execute(connection, """
        SET QUOTED_IDENTIFIER ON;
        INSERT INTO dbo.AspNetUsers (Id,Nombres,Activo) VALUES (N'sql-test-editor',N'Editor temporal',1);
        INSERT INTO dbo.AspNetUserRoles (UserId,RoleId) SELECT N'sql-test-editor',r.Id FROM dbo.AspNetRoles AS r WHERE r.NormalizedName=N'ADMINISTRADOR';
        INSERT INTO dbo.ConfiguracionHYT (Id,Ruc,RazonSocial,UsuarioRegistro) VALUES (1,N'00000000000',N'HYT PRUEBA AISLADA',N'sql-test-editor');
        INSERT INTO dbo.Cliente (Codigo,TipoEntidad,RazonSocial,UsuarioRegistro) VALUES (N'CLI1',N'JURIDICA',N'Cliente original',N'sql-test-editor'),(N'CLI2',N'JURIDICA',N'Otro cliente',N'sql-test-editor');
        INSERT INTO dbo.Tienda (ClienteId,Codigo,Nombre,CentroSAPFICO,UsuarioRegistro) VALUES (1,N'T1',N'Tienda original',N'F001',N'sql-test-editor'),(2,N'T2',N'Tienda ajena',N'F002',N'sql-test-editor');
        INSERT INTO dbo.UnidadMedida (Codigo,Descripcion,UsuarioRegistro) VALUES (N'UND',N'Unidad',N'sql-test-editor');
        INSERT INTO dbo.ServicioMaterial (CodigoInterno,Posicion,Descripcion,UnidadMedidaId,UsuarioRegistro) VALUES (N'0001-A',7,N'Material original',1,N'sql-test-editor');
        INSERT INTO dbo.Tarifario (Codigo,Nombre,UsuarioRegistro) VALUES (N'TAR1',N'Tarifa de prueba',N'sql-test-editor');
        INSERT INTO dbo.TarifarioVersion (TarifarioId,NumeroVersion,CodigoMonedaPredeterminada,CodigoTipoIGVPredeterminado,Estado,UsuarioRegistro) VALUES (1,1,N'PEN',N'SIN_IGV',N'VIGENTE',N'sql-test-editor');
        INSERT INTO dbo.TarifarioPartida (VersionId,MaterialId,CodigoMoneda,CodigoTipoIGV,PrecioPEN,PrecioUSD,UsuarioRegistro) VALUES (1,1,N'PEN',N'SIN_IGV',100,NULL,N'sql-test-editor');
        """);
    var budget = await Save(connection, Payload([Manual()]));
    await Execute(connection, """
        INSERT INTO dbo.RolPermiso (RoleId, CodigoPermiso)
        SELECT N'HYT-ADMIN', permiso.Codigo
        FROM dbo.Permiso AS permiso
        WHERE permiso.Codigo LIKE N'PROVEEDORES.%'
           OR permiso.Codigo LIKE N'COSTOS_PROVEEDOR.%'
           OR permiso.Codigo LIKE N'PAGOS_PROVEEDOR.%'
           OR permiso.Codigo LIKE N'TRABAJADORES.%'
           OR permiso.Codigo LIKE N'VACACIONES.%'
           OR permiso.Codigo LIKE N'ASISTENCIA.%'
           OR permiso.Codigo LIKE N'PAGOS_PERSONAL.%'
           OR permiso.Codigo = N'REPORTES_PLANILLAS.CONSULTAR'
           OR permiso.Codigo LIKE N'OBLIGACIONES.%';
        """);
    var appPermissions = await Scalar(connection, """
        CREATE USER [hyt-release-test] WITHOUT LOGIN;
        ALTER ROLE hyt_app_executor ADD MEMBER [hyt-release-test];
        EXECUTE AS USER = 'hyt-release-test';
        SELECT CASE WHEN
            HAS_PERMS_BY_NAME('dbo.spu_CeseTrabajadorHYT_Reingresar', 'OBJECT', 'EXECUTE') = 1
            AND HAS_PERMS_BY_NAME('dbo.spu_EstimadoPrevisionalHYT_Consultar', 'OBJECT', 'EXECUTE') = 1
            AND HAS_PERMS_BY_NAME('dbo.spu_EntidadPrevisionalHYT_GuardarTasa', 'OBJECT', 'EXECUTE') = 1
            AND HAS_PERMS_BY_NAME('dbo.spu_PlanPagoHYT_ConfirmarPago', 'OBJECT', 'EXECUTE') = 1
            AND HAS_PERMS_BY_NAME('dbo.spu_ProgramacionVacacionesHYT_Consultar', 'OBJECT', 'EXECUTE') = 1
            AND HAS_PERMS_BY_NAME('dbo.spu_ProgramacionVacacionesHYT_Guardar', 'OBJECT', 'EXECUTE') = 1
            AND HAS_PERMS_BY_NAME('dbo.spu_ProgramacionVacacionesHYT_Anular', 'OBJECT', 'EXECUTE') = 1
            AND HAS_PERMS_BY_NAME('dbo.spu_ProgramacionVacacionesHYT_Tomar', 'OBJECT', 'EXECUTE') = 1
            AND HAS_PERMS_BY_NAME('dbo.ProgramacionVacacionesHYT', 'OBJECT', 'UPDATE') = 0
            AND HAS_PERMS_BY_NAME('dbo.TrabajadorHYT', 'OBJECT', 'UPDATE') = 0
        THEN 1 ELSE 0 END;
        REVERT;
        DROP USER [hyt-release-test];
        """);
    Check(Convert.ToInt32(appPermissions) == 1, "El rol restringido ejecuta los nuevos procedimientos de Planillas y no actualiza tablas directamente");
    var payroll = new SqlSupplierPaymentsRepository(
        new GestionServicios.Infrastructure.SqlConnectionFactory(localConnection + "Initial Catalog=" + testDatabase + ";"));
    IWorkersRepository workers = payroll;
    var hireDate = new DateOnly(2025, 1, 1);
    var emptyObligations = await payroll.ObligationsAsync(actor, new(2026, 10, 1), default);
    Check(emptyObligations.Obligaciones.Length == 0 && emptyObligations.Polizas.Length == 0,
        "Un mes sin obligaciones ni pólizas devuelve dos listas vacías");
    var cargo = await workers.SavePositionAsync(actor, new(0, "Supervisor", true, []), default);
    var payrollConcepts = await payroll.ConceptsAsync(actor, default);
    var family = payrollConcepts.Single(concept => concept.Nombre == "Asignación familiar");
    var pension = payrollConcepts.Single(concept => concept.Regimen == "AFP");
    var onpPension = payrollConcepts.Single(concept => concept.Regimen == "ONP");
    Check(payrollConcepts.Count == 4 && payrollConcepts.Any(concept => concept.Nombre == "Bono" && concept.Valor is null),
        "Se siembran los cuatro conceptos con valores opcionales");
    await payroll.SaveConceptAsync(actor, family with { Valor = 100m }, default);
    var workerId = await workers.SaveWorkerAsync(actor,
        new(null, "00001234", "Personal temporal", "PLANILLA", hireDate, true, null, true, "Banco temporal", "0000000042",
            cargo, 1500.50m, true, new(new(8, 0), new(17, 0), "AFP", "Prima AFP", "SEMANAL"),
            "00012345678901234567", true, [family.ConceptoId]), default);
    var externalId = await workers.SaveWorkerAsync(actor,
        new(null, "EXT-01", "Externo temporal", "EXTERNO", hireDate, true, null, false, null, null,
            null, 900m, true, new(null, null, null, null, "SEMANAL")), default);
    var worker = (await workers.WorkersAsync(actor, workerId, null, null, 1, default)).Single();
    Check(worker.Cci == "00012345678901234567" &&
        (await workers.WorkersAsync(actor, null, "00001234", null, 1, default)).Single().Cci is null,
        "El CCI conserva ceros iniciales y se oculta en el listado");
    Check(worker.CargoId == cargo && worker.CargoName == "Supervisor" && worker.MonthlySalary == 1500.50m,
        "La ficha recupera el cargo seleccionado y el sueldo mensual");
    Check(worker.PaySettings is { Pension: "AFP", Afp: "Prima AFP", Frequency: "SEMANAL", Entry.Hour: 8, Exit.Hour: 17 },
        "La ficha conserva horario habitual, AFP y frecuencia");
    Check(worker.Kind == "PLANILLA" && worker.Document == "00001234" && worker.Account == "0000000042",
        "La ficha de personal conserva tipo y ceros de documento y cuenta");
    var external = (await workers.WorkersAsync(actor, null, null, "EXTERNO", 1, default)).Single();
    Check(external.Id == externalId && external.Kind == "EXTERNO", "El filtro separa el personal externo");

    var periodInput = new VacationPeriodInput(hireDate, hireDate.AddYears(1).AddDays(-1), 10);
    await ExpectFailure(() => workers.SaveVacationPeriodAsync(actor, externalId, periodInput, default),
        "trabajador en planilla", "Vacaciones rechaza un período para personal externo");
    var periodId = await workers.SaveVacationPeriodAsync(actor, workerId, periodInput, default);
    var vacation = new VacationInput(periodId, new(2026, 1, 5), new(2026, 1, 8), 4, "APROBADA", null, null);
    var vacationId = await workers.SaveVacationAsync(actor, workerId, vacation, default);
    Check((await workers.WorkersAsync(actor, workerId, null, null, 1, default)).Single().PendingVacationDays == 6,
        "La salida aprobada reduce el saldo de vacaciones del listado");
    var vacations = await workers.VacationsAsync(actor, workerId, new(2026, 2, 1), default);
    Check(vacations.Periods.Single() is { Taken: 4, Available: 6 } &&
        vacations.Entries.Single().Id == vacationId, "Las vacaciones aprobadas aparecen en el historial y reducen el saldo");
    await ExpectFailure(() => workers.SaveVacationAsync(actor, workerId, vacation with { From = new(2026, 1, 7), To = new(2026, 1, 10) }, default),
        "superponen", "Vacaciones rechaza fechas superpuestas");
    await ExpectFailure(() => workers.SaveVacationAsync(actor, workerId,
        vacation with { From = new(2026, 1, 12), To = new(2026, 1, 18), Days = 7 }, default),
        "exceden", "Vacaciones rechaza una aprobación mayor al saldo");
    await workers.SaveVacationAsync(actor, workerId,
        vacation with { Id = vacationId, Version = vacations.Entries.Single().Version, Status = "ANULADA" }, default);
    Check((await workers.WorkersAsync(actor, workerId, null, null, 1, default)).Single().PendingVacationDays == 10,
        "Anular la salida restituye el saldo de vacaciones del listado");
    vacations = await workers.VacationsAsync(actor, workerId, new(2026, 2, 1), default);
    Check(vacations.Periods.Single().Available == 10 && vacations.Entries.Single().Status == "ANULADA",
        "Anular vacaciones devuelve días al saldo y conserva el registro");

    // Firma: FRANCO LARA - 04/12/2026 | Programación de vacaciones: periodos, cruces, edición, anulación, marcado como tomada, auditoría y contador del listado.
    Check((await workers.WorkersAsync(actor, workerId, null, null, 1, default)).Single().ScheduledVacations == 0 &&
        (await workers.WorkersAsync(actor, externalId, null, null, 1, default)).Single().ScheduledVacations is null,
        "El listado informa cero periodos programados y omite el contador para personal externo");
    var firstTerm = new VacationScheduleInput(new(2027, 2, 1), new(2027, 2, 15), "  Primer tramo  ", null, null);
    var firstTermId = await workers.SaveVacationScheduleAsync(actor, workerId, firstTerm, default);
    await workers.SaveVacationScheduleAsync(actor, workerId, firstTerm with { From = new(2027, 8, 1), To = new(2027, 8, 15), Note = null }, default);
    await ExpectFailure(() => workers.SaveVacationScheduleAsync(actor, workerId, firstTerm with { From = new(2027, 2, 15), To = new(2027, 2, 20) }, default),
        "se cruzan", "La programación rechaza periodos que se cruzan");
    await ExpectFailure(() => workers.SaveVacationScheduleAsync(actor, workerId, firstTerm with { From = new(2027, 3, 10), To = new(2027, 3, 1) }, default),
        "no puede ser anterior", "La programación rechaza una fecha de fin anterior a la de inicio");
    await ExpectFailure(() => workers.SaveVacationScheduleAsync(actor, externalId, firstTerm, default),
        "trabajador en planilla", "La programación rechaza al personal externo");
    var schedule = await workers.VacationScheduleAsync(actor, workerId, default);
    Check(schedule.Count == 2 && schedule[0] is { Days: 15, Note: "Primer tramo" } && schedule[1].Note is null &&
        (await workers.WorkersAsync(actor, workerId, null, null, 1, default)).Single().ScheduledVacations == 2,
        "La programación lista los periodos con días calendario y el listado cuenta dos periodos");
    await workers.SaveVacationScheduleAsync(actor, workerId,
        firstTerm with { To = new(2027, 2, 20), Note = "Ampliado", Id = firstTermId, Version = schedule[0].Version }, default);
    await ExpectFailure(() => workers.SaveVacationScheduleAsync(actor, workerId,
        firstTerm with { Id = firstTermId, Version = schedule[0].Version }, default), "cambio", "La programación rechaza una versión desactualizada");
    schedule = await workers.VacationScheduleAsync(actor, workerId, default);
    Check(schedule[0] is { Days: 20, Note: "Ampliado" }, "La programación actualiza fechas, días y observación");
    await ExpectFailure(() => workers.CancelVacationScheduleAsync(actor, externalId, firstTermId, schedule[0].Version, "Otro", default),
        "cambio", "La programación no anula periodos de otro trabajador");
    await ExpectFailure(() => workers.CancelVacationScheduleAsync(actor, workerId, firstTermId, schedule[0].Version, "   ", default),
        "motivo", "La anulación exige motivo");
    await workers.CancelVacationScheduleAsync(actor, workerId, firstTermId, schedule[0].Version, "  Cambio de turno  ", default);
    schedule = await workers.VacationScheduleAsync(actor, workerId, default);
    Check(schedule.Count == 2 && schedule[0] is { Status: "ANULADA", CancelReason: "Cambio de turno", CancelledAt: not null } &&
        (await workers.WorkersAsync(actor, workerId, null, null, 1, default)).Single().ScheduledVacations == 1,
        "La anulación conserva el período con motivo y deja de contarlo en el listado");
    await ExpectFailure(() => workers.SaveVacationScheduleAsync(actor, workerId,
        firstTerm with { Id = firstTermId, Version = schedule[0].Version }, default), "cambio", "Un período anulado no se edita");
    var reusedId = await workers.SaveVacationScheduleAsync(actor, workerId, firstTerm, default);
    Check(reusedId != firstTermId, "Las fechas de un período anulado se pueden volver a programar");
    var takenTerm = (await workers.VacationScheduleAsync(actor, workerId, default)).Single(item => item.Id == reusedId);
    await ExpectFailure(() => workers.TakeVacationScheduleAsync(actor, workerId, reusedId, takenTerm.Version, periodId, default),
        "exceden", "Marcar como tomada respeta el saldo del período de días reconocidos");
    var bigPeriodId = await workers.SaveVacationPeriodAsync(actor, workerId, new(new(2026, 1, 1), new(2026, 12, 31), 30), default);
    await workers.TakeVacationScheduleAsync(actor, workerId, reusedId, takenTerm.Version, bigPeriodId, default);
    takenTerm = (await workers.VacationScheduleAsync(actor, workerId, default)).Single(item => item.Id == reusedId);
    var balance = await workers.VacationsAsync(actor, workerId, new(2027, 3, 1), default);
    Check(takenTerm is { Status: "TOMADA", VacationId: not null, VacationStatus: "APROBADA" } &&
        balance.Entries.Any(entry => entry.Id == takenTerm.VacationId && entry is { Days: 15, Status: "APROBADA" }) &&
        balance.Periods.Single(period => period.Id == bigPeriodId).Available == 15,
        "Marcar como tomada registra la salida aprobada y descuenta el saldo");
    await ExpectFailure(() => workers.TakeVacationScheduleAsync(actor, workerId, reusedId, takenTerm.Version, bigPeriodId, default),
        "cambio", "Un período tomado no se vuelve a tomar");
    await ExpectFailure(() => workers.CancelVacationScheduleAsync(actor, workerId, reusedId, takenTerm.Version, "Tarde", default),
        "cambio", "Un período tomado no se anula desde la programación");
    await ExpectFailure(() => workers.SaveVacationScheduleAsync(actor, workerId, firstTerm with { Note = "Encima de tomada" }, default),
        "se cruzan", "Un período tomado sigue bloqueando cruces");
    Check(Convert.ToInt32(await Scalar(connection, $"SELECT COUNT(1) FROM dbo.EventoAuditoria WHERE Entidad = N'ProgramacionVacacionesHYT' AND RegistroId = N'{firstTermId}'")) == 3 &&
        Convert.ToInt32(await Scalar(connection, $"SELECT COUNT(1) FROM dbo.EventoAuditoria WHERE Entidad = N'ProgramacionVacacionesHYT' AND RegistroId = N'{reusedId}' AND Accion = N'TOMAR'")) == 1,
        "La programación audita alta, edición, anulación y toma");

    var shiftInput = new WorkShiftInput(null, null, new(2026, 11, 9, 8, 0, 0), null, 0);
    var shiftId = await workers.SaveShiftAsync(actor, workerId, shiftInput, default);
    await ExpectFailure(() => workers.SaveShiftAsync(actor, workerId, shiftInput with { Entry = shiftInput.Entry.AddHours(1) }, default),
        "superpone", "Asistencia rechaza otra jornada mientras la anterior está abierta");
    var shift = (await workers.ShiftsAsync(actor, workerId, null, null, shiftId, 1, default)).Single();
    Check(shift.Exit is null && shift.Entry == shiftInput.Entry, "La jornada abierta conserva la hora local de entrada");
    var closedShift = shiftInput with { Id = shiftId, Version = shift.Version, Exit = shift.Entry.AddHours(9), ExtraMinutes = 60 };
    await ExpectFailure(() => workers.SaveShiftAsync(actor, workerId, closedShift with { ExtraMinutes = 541 }, default),
        "minutos extras", "Asistencia rechaza minutos extra mayores a la duración");
    await workers.SaveShiftAsync(actor, workerId, closedShift, default);
    var month = (await workers.ShiftsAsync(actor, workerId, new(2026, 11, 1), new(2026, 11, 30), null, 1, default)).Single();
    Check(month.Exit == closedShift.Exit && month.ExtraMinutes == 60 && month.PeriodExtraMinutes == 60,
        "Asistencia registra la salida y consolida los minutos extra del mes");
    var planStart = new DateOnly(2026, 11, 9);
    var draftPlan = await payroll.PlanAsync(actor, "SEMANAL", planStart, default);
    var suggested = draftPlan.Filas.Single(row => row.TrabajadorId == workerId);
    Check(draftPlan.VerCuenta && suggested is { Banco: "Banco temporal", Cuenta: "00012345678901234567", Cci: null, Cargo: "Supervisor" },
        "La precarga autorizada muestra banco y CCI con ceros iniciales");
    await Execute(connection, "DELETE FROM dbo.RolPermiso WHERE RoleId=N'HYT-ADMIN' AND CodigoPermiso=N'TRABAJADORES.CUENTA';");
    try
    {
        var maskedPlan = await payroll.PlanAsync(actor, "SEMANAL", planStart, default);
        Check(!maskedPlan.VerCuenta && maskedPlan.Filas.All(row => row.Banco is null && row.Cuenta is null),
            "El listado de planificación protege la cuenta bancaria según permisos");
    }
    finally
    {
        await Execute(connection, "INSERT INTO dbo.RolPermiso(RoleId,CodigoPermiso) VALUES (N'HYT-ADMIN',N'TRABAJADORES.CUENTA');");
    }
    Check(worker.Concepts?.SequenceEqual([family.ConceptoId]) == true &&
        suggested.ImporteExtra == 100m && suggested.Descuento == 0m &&
        suggested.Ajustes!.Single().ConceptoId == family.ConceptoId &&
        draftPlan.Conceptos!.Any(concept => concept.ConceptoId == pension.ConceptoId && concept.Previsional),
        "La planificación semanal precarga asignación familiar y ofrece AFP como cargo manual");
    var alternateStart = planStart.AddDays(-7);
    await payroll.SavePlanAsync(actor, "SEMANAL", alternateStart, null, [new()
    {
        TrabajadorId = workerId, Base = 800m,
        Ajustes = [new("ABONO", alternateStart, null, family.Nombre, 0, 100m, family.ConceptoId),
            new("DESCUENTO", alternateStart, null, pension.Nombre, 0, 99m, pension.ConceptoId, 10m)]
    }], default);
    var alternate = await payroll.PlanAsync(actor, "SEMANAL", alternateStart, default);
    var alternateWorker = alternate.Filas.Single(row => row.TrabajadorId == workerId);
    Check(alternateWorker.Neto == 820m, "SQL vuelve a calcular el porcentaje con la base de la planificación");
    Check(alternate.PorIncorporar && alternate.Filas.Single(row => row.TrabajadorId == externalId) is { Tipo: "EXTERNO", Base: 225m },
        "La planificación pendiente precarga al externo que falta y conserva los importes registrados");
    await ExpectFailure(() => payroll.ConfirmPlanAsync(actor, "SEMANAL", alternateStart, alternate.VersionFila!,
        alternateStart, "PAGO INCOMPLETO", default), "incorporar", "Confirmar el pago requiere guardar las incorporaciones");
    await ExpectFailure(() => payroll.ReadBatchAsync(actor, alternate.PlanId!.Value, alternate.VersionFila!, "PLANILLA", default),
        "incorporar", "Exportar requiere guardar las incorporaciones");
    var adjustment = alternateWorker.Ajustes!;
    await payroll.SavePlanAsync(actor, "SEMANAL", alternateStart, alternate.VersionFila, [new()
    {
        TrabajadorId = workerId, Base = 800m, Ajustes = [adjustment[0], adjustment[1] with { Importe = 90m, Porcentaje = null }]
    }, new() { TrabajadorId = externalId, Base = 900m }], default);
    var updatedAlternate = await payroll.PlanAsync(actor, "SEMANAL", alternateStart, default);
    Check(updatedAlternate.Filas.Single(row => row.TrabajadorId == workerId).Neto == 810m,
        "El AFP admite reemplazar el cálculo por el importe editado");
    Check(!updatedAlternate.PorIncorporar && (await payroll.ReportPlanAsync(actor, "SEMANAL", alternateStart, default))
        .Filas.Any(row => row.TrabajadorId == externalId && row.Base == 900m),
        "Guardar incorpora al externo al detalle persistido del reporte");
    Check(draftPlan.Filas.Length == 2 && draftPlan.Filas.Any(row => row.Tipo == "EXTERNO" && row.Base == 225m)
        && draftPlan.Filas.Any(row => row.Tipo == "PLANILLA" && row.Base == 375.13m && row.MinutosExtra == 0),
        "La precarga semanal divide entre cuatro el sueldo mensual de personal y externos");
    Check((await payroll.PlanAsync(actor, "QUINCENAL", new(2026, 11, 16), default)).Hasta == new DateOnly(2026, 11, 30)
        && (await payroll.PlanAsync(actor, "MENSUAL", new(2026, 11, 1), default)).Filas.Length == 0,
        "La planificación distingue la quincena y el mes y filtra por frecuencia");
    var biweeklyWorkerId = await workers.SaveWorkerAsync(actor,
        new(null, "QUINC-01", "Personal quincenal", "PLANILLA", new(2027, 2, 1), true, null, false, null, null,
            cargo, 1600.01m, true, new(null, null, "AFP", "Prima AFP", "QUINCENAL"), Concepts: [family.ConceptoId]), default);
    var firstHalf = await payroll.PlanAsync(actor, "QUINCENAL", new(2027, 2, 1), default);
    var secondHalf = await payroll.PlanAsync(actor, "QUINCENAL", new(2027, 2, 16), default);
    Check(firstHalf.Hasta == new DateOnly(2027, 2, 15) && firstHalf.Filas.Single() is
        { Base: 800.01m, ImporteExtra: 0m, Descuento: 0m } &&
        firstHalf.Conceptos!.All(concept => concept.ConceptoId != family.ConceptoId && concept.ConceptoId != pension.ConceptoId),
        "La primera quincena carga media remuneración sin asignación familiar ni pensión");
    var secondRow = secondHalf.Filas.Single();
    Check(secondHalf.Hasta == new DateOnly(2027, 2, 28) && secondRow is
        { Base: 800m, SueldoMensual: 1600.01m, ImporteExtra: 100m, Descuento: 0m, Neto: 900m } &&
        secondRow.Ajustes!.Single().ConceptoId == family.ConceptoId &&
        secondHalf.Conceptos!.Any(concept => concept.ConceptoId == pension.ConceptoId && concept.BaseMensual),
        "La segunda quincena precarga asignación familiar y permite agregar AFP sobre el sueldo mensual");
    await payroll.SavePlanAsync(actor, "QUINCENAL", secondHalf.Desde, null,
        [new()
        {
            TrabajadorId = biweeklyWorkerId, Base = 700m,
            Ajustes = [.. secondRow.Ajustes!, new("DESCUENTO", secondHalf.Desde, null, pension.Nombre,
                0, 0m, pension.ConceptoId, 10m, secondRow.SueldoMensual)]
        }], default);
    Check((await payroll.PlanAsync(actor, "QUINCENAL", secondHalf.Desde, default)).Filas.Single() is
        { Base: 700m, ImporteExtra: 100m, Descuento: 160m, Neto: 640m },
        "Editar el pago quincenal conserva la base mensual del AFP al guardar");
    var planRows = draftPlan.Filas.Select(row => new PayPlanLineInput
    {
        TrabajadorId = row.TrabajadorId, Base = 350m,
        Ajustes = row.TrabajadorId == workerId
            ? [new("EXTRA", planStart, null, "Trabajo sin presupuesto", 2, 50m),
                new("DESCUENTO", planStart, "PPTO-1", "Material repuesto", 0, 25m)]
            : []
    }).ToArray();
    var planId = await payroll.SavePlanAsync(actor, "SEMANAL", planStart, null, planRows, default);
    var savedPlan = await payroll.PlanAsync(actor, "SEMANAL", planStart, default);
    Check(savedPlan.PlanId == planId && savedPlan.Filas.Single(row => row.TrabajadorId == workerId).Neto == 375m,
        "El plan guardado conserva el ajuste de base, extras y descuentos");
    var reportPlan = await payroll.ReportPlanAsync(actor, "SEMANAL", planStart, default);
    Check(reportPlan.VerCuenta && reportPlan.Filas.Single(row => row.TrabajadorId == workerId) is
        { MinutosExtra: 120, Cci: "00012345678901234567", Ajustes.Length: 2 } &&
        savedPlan.VerCuenta && savedPlan.Filas.Single(row => row.TrabajadorId == workerId) is
        { Banco: "Banco temporal", Cuenta: "00012345678901234567", Cci: null },
        "El reporte concilia los ajustes y devuelve el CCI solo en modo reporte");
    await ExpectFailure(() => payroll.SavePlanAsync(actor, "SEMANAL", planStart, null, planRows, default),
        "cambio", "El plan rechaza una versión desactualizada");

    var personalMonth = new DateOnly(2026, 10, 1);
    var catalog = await payroll.CatalogAsync(actor, default);
    Check(catalog.Bancos.Length == 21 && catalog.Entidades.Count(item => item.Regimen == "AFP") == 4
        && catalog.Entidades.Any(item => item.Nombre == "ONP"), "Los catálogos incluyen los bancos y entidades de previsión");
    var obligation = new PayrollObligation(0, "AFP", "Prima AFP", personalMonth, 150m,
        personalMonth.AddDays(8), null, null, [], "");
    var obligationId = await payroll.SaveObligationAsync(actor, obligation, default);
    await payroll.SaveObligationAsync(actor, obligation with { Tipo = "ONP", Entidad = "ONP" }, default);
    var prima = (await payroll.PensionEstimatesAsync(actor, personalMonth, default, includeWorkers: true)).Single(row => row.Entidad == "Prima AFP");
    Check(prima is { Porcentaje: 10m, BaseMensual: 1500.50m, Estimado: 150.05m } &&
        prima.Trabajadores?.Single() is { Documento: "00001234", SueldoMensual: 1500.50m, Estimado: 150.05m },
        "La estimación de AFP detalla los trabajadores afiliados y sus aportes");
    var pensionDetailTest = new DateOnly(2026,10,1);
    var contribution = new PensionPlanLine(0,null,"AFP","Prima AFP",999m,pensionDetailTest.AddDays(10),
        [new("00001234",175.45m)]);
    await ExpectFailure(() => payroll.SavePensionPlanAsync(actor,pensionDetailTest,
        [contribution with { Aportes=[new("INVALIDO",175.45m)] }],default),
        "trabajadores ajenos", "Pensiones rechaza trabajadores ajenos a la entidad");
    var detailMonth = pensionDetailTest.AddMonths(1);
    var eligiblePrima = (await payroll.PensionEstimatesAsync(actor,detailMonth,default,true)).Single(row => row.Entidad=="Prima AFP");
    var editedContributions = eligiblePrima.Trabajadores!.Select(row => new PensionWorkerContribution(row.Documento,7.25m)).ToArray();
    await payroll.SavePensionPlanAsync(actor,detailMonth,[contribution with
        { Vencimiento=detailMonth.AddDays(10), Aportes=editedContributions }],default);
    var savedContributions = (await payroll.ObligationsAsync(actor,detailMonth,default)).Obligaciones.Single(row => row.Tipo=="AFP");
    Check(savedContributions.Importe==editedContributions.Sum(row => row.Aporte) &&
        savedContributions.Aportes?.Length==editedContributions.Length &&
        savedContributions.Aportes.All(row => row.Estimado==7.25m),
        "Pensiones calcula el total desde los aportes editados y recupera su detalle");
    await payroll.SavePensionRateAsync(actor, "Prima AFP", 12.5m, default);
    prima = (await payroll.PensionEstimatesAsync(actor, personalMonth, default)).Single(row => row.Entidad == "Prima AFP");
    Check(prima is { Porcentaje: 12.5m, Estimado: 187.56m } &&
        (await payroll.ObligationsAsync(actor, personalMonth, default)).Obligaciones.Single(row => row.ObligacionId == obligationId).Importe == 150m,
        "El porcentaje editable actualiza el estimado y conserva el importe registrado");
    await ExpectFailure(() => payroll.SaveObligationAsync(actor, obligation with
        { FechaPago = personalMonth, ReferenciaPago = "Alta pagada" }, default),
        "Revise la entidad", "El alta de una obligación exige estado pendiente");
    var sctrToday = DateOnly.FromDateTime(TimeZoneInfo.ConvertTime(DateTimeOffset.UtcNow,
        TimeZoneInfo.FindSystemTimeZoneById("America/Lima")).DateTime);
    await payroll.SavePolicyAsync(actor,
        new(0, "Aseguradora temporal", "SCTR-01", "SALUD", sctrToday.AddDays(-5), sctrToday.AddDays(10), [], "",
            [new(workerId, ""), new(externalId, "")]), default);
    var obligations = await payroll.ObligationsAsync(actor, personalMonth, default);
    var savedObligation = obligations.Obligaciones.Single(item => item.ObligacionId == obligationId);
    Check(obligations.Obligaciones.Length == 2 && savedObligation.Estado == "VENCIDA" &&
        obligations.Polizas.Single().Estado == "POR_VENCER", "AFP, ONP y SCTR muestran sus vencimientos");
    Check(obligations.Polizas.Single().Trabajadores?.Length == 2, "Una póliza SCTR cubre a dos trabajadores");
    var pensionDocs = new GestionServicios.Application.Followup.DocumentAttachment[]
    {
        new("pago.pdf", $"PagoPensiones/{obligationId}/{Guid.NewGuid():N}.pdf", "application/pdf", 10, new string('A',64)),
        new("constancia.png", $"PagoPensiones/{obligationId}/{Guid.NewGuid():N}.png", "image/png", 20, new string('B',64))
    };
    var paidObligation = savedObligation with
    {
        FechaPago = sctrToday, ReferenciaPago = "PAGO-AFP", ObservacionPago = "Pago del mes", AdjuntosPago = pensionDocs
    };
    await ExpectFailure(() => payroll.SaveObligationAsync(actor, paidObligation, default),
        "aportes individuales", "Pensiones no confirma un pago sin desglose guardado");
    await payroll.SavePensionPlanAsync(actor, personalMonth,
        [new(obligationId, Convert.ToHexString(savedObligation.VersionFila), "AFP", "Prima AFP",
            150m, savedObligation.Vencimiento, [new("00001234", 150m)])], default);
    paidObligation = paidObligation with
    {
        VersionFila = (await payroll.ObligationsAsync(actor, personalMonth, default)).Obligaciones.Single(row => row.ObligacionId == obligationId).VersionFila
    };
    await payroll.SaveObligationAsync(actor, paidObligation, default);
    await ExpectFailure(() => payroll.SaveObligationAsync(actor, paidObligation, default),
        "cambio", "Una versión anterior no sobrescribe el pago de la obligación");
    obligations = await payroll.ObligationsAsync(actor, personalMonth, default);
    Check(obligations.Obligaciones.Single(item => item.ObligacionId == obligationId) is
        { Estado: "PAGADA", ReferenciaPago: "PAGO-AFP" }, "La obligación pagada conserva fecha y referencia");
    var paidForScheduling = obligations.Obligaciones.Single(item => item.ObligacionId == obligationId);
    Check(paidForScheduling.AportesCuadrados() && paidForScheduling.Aportes?.Single().Estimado == 150m,
        "El desglose pagado conserva el aporte guardado y coincide con el total");
    Check(paidForScheduling.ObservacionPago == "Pago del mes" && paidForScheduling.AdjuntosPago?.SequenceEqual(pensionDocs) == true,
        "Pensiones conserva la observación y los dos documentos de una confirmación");
    await ExpectFailure(() => payroll.SaveObligationAsync(actor, paidForScheduling with
        { Vencimiento = paidForScheduling.Vencimiento.AddDays(1), FechaPago = null, ReferenciaPago = null, ObservacionPago = null, AdjuntosPago = null },
        default, preservePayment: true), "pagada y cerrada", "Pensiones protege contra cambios una obligación pagada");
    var pensionPlanMonth = new DateOnly(2025,3,1);
    var monthlyLines = new PensionPlanLine[]
    {
        new(0,null,"AFP","Prima AFP",170.25m,pensionPlanMonth.AddDays(10)),
        new(0,null,"ONP","ONP",130.75m,pensionPlanMonth.AddDays(12))
    };
    await ExpectFailure(() => payroll.SavePensionPlanAsync(actor, pensionPlanMonth,
        [monthlyLines[0], monthlyLines[1] with { Importe = 0 }], default),
        "Revise la entidad", "Pensiones revierte todo el mes si una entidad no es válida");
    var revertedPension = await payroll.ObligationsAsync(actor,pensionPlanMonth,default);
    Check(revertedPension.PlanId is null && revertedPension.Obligaciones.Length==0,
        "Pensiones no conserva un correlativo ni filas parciales tras un guardado fallido");
    var pensionPlanId = await payroll.SavePensionPlanAsync(actor,pensionPlanMonth,monthlyLines,default);
    var monthlyPlan = await payroll.ObligationsAsync(actor,pensionPlanMonth,default);
    var monthlyAfp = monthlyPlan.Obligaciones.Single(row => row.Tipo=="AFP");
    Check(monthlyPlan.PlanId==pensionPlanId && monthlyPlan.Obligaciones.Length==2,
        "Pensiones registra dos entidades bajo un correlativo mensual");
    var updatedPensionId = await payroll.SavePensionPlanAsync(actor,pensionPlanMonth,
        [monthlyLines[0] with { Id=monthlyAfp.ObligacionId, VersionHex=Convert.ToHexString(monthlyAfp.VersionFila), Importe=175.50m }],default);
    Check(updatedPensionId==pensionPlanId &&
        (await payroll.ObligationsAsync(actor,pensionPlanMonth,default)).Obligaciones.Single(row => row.Tipo=="AFP").Importe==175.50m,
        "Editar una entidad conserva el correlativo mensual y guarda el importe");
    var advance = new PersonalMovementInput(Guid.NewGuid(), workerId, "ADELANTO", personalMonth,
        "Adelanto regular", 200m, "PEN", "SEMANAL", personalMonth, personalMonth.AddDays(6), "A-01", null);
    var advanceId = await payroll.RegisterMovementAsync(actor, advance, default);
    Check(await payroll.RegisterMovementAsync(actor, advance, default) == advanceId, "Reintento conserva un solo adelanto");
    await payroll.RegisterMovementAsync(actor, advance with
    {
        OperationId = Guid.NewGuid(), Concept = "REMUNERACION", Date = personalMonth.AddDays(14),
        Description = "Primera quincena", Amount = 1000m, Frequency = "QUINCENAL",
        PeriodTo = personalMonth.AddDays(14), Reference = null
    }, default);
    var staffPayment = advance with
    {
        OperationId = Guid.NewGuid(), Concept = "PAGO", Date = personalMonth.AddDays(15),
        Description = "Pago a cuenta", Amount = 500m, Reference = "P-01"
    };
    await payroll.RegisterMovementAsync(actor, staffPayment, default);
    var personalAccount = await payroll.AccountAsync(actor, workerId, personalMonth, default);
    Check(personalAccount?.Saldos.Single() is { Adelantado: 200m, Pagado: 500m, Saldo: 300m } &&
        personalAccount.Movimientos.Length == 3, "Estado de cuenta concilia adelanto, remuneración y pago");
    await ExpectFailure(() => payroll.RegisterMovementAsync(actor, staffPayment with { OperationId = Guid.NewGuid(), Amount = 301m }, default),
        "excede el saldo", "Personal rechaza un pago mayor al saldo");
    await payroll.CloseMonthAsync(actor, personalMonth, default);
    Check((await payroll.AccountAsync(actor, workerId, personalMonth, default))?.Cerrado == true, "El estado de cuenta identifica un mes cerrado");
    var monthlyStaff = await payroll.ReportAsync(actor, personalMonth, null, null, default);
    Check(monthlyStaff.Cerrado && monthlyStaff.Personal.Single() is { Adelantado: 200m, Pagado: 500m, Saldo: 300m },
        "El reporte mensual de personal concilia con el estado de cuenta");
    await ExpectFailure(() => payroll.RegisterMovementAsync(actor, staffPayment with { OperationId = Guid.NewGuid(), Amount = 1m }, default),
        "mes cerrado", "No se registran movimientos en un mes cerrado");
    var terminationDate = new DateOnly(2026, 11, 9);
    var termination = new PersonalTerminationInput(Guid.NewGuid(), workerId, terminationDate, terminationDate, "Cese de prueba");
    var terminationId = await payroll.RegisterTerminationAsync(actor, termination, default);
    Check(await payroll.RegisterTerminationAsync(actor, termination, default) == terminationId, "El cese es idempotente");
    await payroll.RegisterMovementAsync(actor, staffPayment with
    {
        OperationId = Guid.NewGuid(), Concept = "VACACIONES_PENDIENTES", Date = terminationDate,
        Description = "Vacaciones valorizadas al cese", Amount = 100m, TerminationId = terminationId, Reference = null
    }, default);
    var finalAccount = await payroll.AccountAsync(actor, workerId, new(2026, 11, 1), default);
    Check(finalAccount is { Activo: false } && finalAccount.Ceses.Single().CeseId == terminationId &&
        finalAccount.Saldos.Single() is { SaldoAnterior: 300m, Saldo: 400m },
        "El trabajador cesado conserva saldo previo y conceptos del cese");
    Check((await workers.WorkersAsync(actor, workerId, null, null, 1, default, false)).Single().Active == false &&
        (await workers.WorkersAsync(actor, workerId, null, null, 1, default, true)).Count == 0,
        "El filtro por estado encuentra al trabajador cesado");
    var reentryDate = terminationDate.AddDays(1);
    var reentryOperation = Guid.NewGuid();
    await ExpectFailure(() => payroll.RegisterReentryAsync(actor, reentryOperation, workerId, terminationId, terminationDate, null, default),
        "no es posterior", "Reingreso rechaza la fecha de cese");
    Check(await payroll.RegisterReentryAsync(actor, reentryOperation, workerId, terminationId, reentryDate, "Retorno de prueba", default) == terminationId &&
        await payroll.RegisterReentryAsync(actor, reentryOperation, workerId, terminationId, reentryDate, "Retorno de prueba", default) == terminationId,
        "El reingreso es idempotente");
    var reentered = (await workers.WorkersAsync(actor, workerId, null, null, 1, default, true)).Single();
    var reenteredAccount = await payroll.AccountAsync(actor, workerId, new(2026, 11, 1), default);
    Check(reentered.Active && DateOnly.FromDateTime(reentered.StartDate) == reentryDate &&
        reenteredAccount!.Ceses.Single() is { MotivoReingreso: "Retorno de prueba" } savedTermination &&
        savedTermination.FechaCese == terminationDate && savedTermination.FechaReingreso == reentryDate &&
        reenteredAccount.Saldos.Single().Saldo == 400m,
        "El reingreso actualiza la ficha y conserva el cese y su saldo");
    await Execute(connection, $"UPDATE dbo.TrabajadorHYT SET FechaIngreso = '20261111' WHERE TrabajadorId = {externalId};");
    await ExpectFailure(() => payroll.ConfirmPlanAsync(actor, "SEMANAL", planStart, savedPlan.VersionFila!,
        reentryDate, "TRANSFERENCIA-PLAN", default), "fecha del movimiento", "Una fila inválida revierte el pago de toda la planilla");
    Check((await payroll.PlanAsync(actor, "SEMANAL", planStart, default)).FechaPago is null &&
        Convert.ToInt32(await Scalar(connection, "SELECT COUNT(1) FROM dbo.MovimientoPersonalHYT WHERE Referencia = N'TRANSFERENCIA-PLAN';")) == 0,
        "El fallo conserva el período abierto y sin pagos parciales");
    await Execute(connection, $"UPDATE dbo.TrabajadorHYT SET FechaIngreso = '20250101' WHERE TrabajadorId = {externalId};");
    Check(await payroll.ConfirmPlanAsync(actor, "SEMANAL", planStart, savedPlan.VersionFila!,
        reentryDate, "TRANSFERENCIA-PLAN", default) == planId &&
        await payroll.ConfirmPlanAsync(actor, "SEMANAL", planStart, savedPlan.VersionFila!,
            reentryDate, "TRANSFERENCIA-PLAN", default) == planId, "Confirmar un pago de planilla es idempotente");
    var confirmedPlan = await payroll.ReportPlanAsync(actor, "SEMANAL", planStart, default);
    var paymentReceipt = await payroll.ReceiptAsync(actor, planId, workerId, default);
    Check(paymentReceipt is { Pagado: true, Importe: 375m, CuentaUltimos4: "4567", Banco: "Banco temporal",
        Moneda: "PEN", Operacion: "TRANSFERENCIA-PLAN" } &&
        confirmedPlan.Filas.Single(row => row.TrabajadorId == workerId).PuedeImprimirConstancia,
        "La constancia lee el movimiento real y solo devuelve el final del CCI abonado");
    Check(await payroll.ReceiptAsync(actor, planId, externalId, default) is { Pagado: true, CuentaUltimos4: null },
        "Una confirmación sin cuenta deja ese dato faltante para la constancia");
    Check(await payroll.ReceiptAsync(actor, planId, 999999, default) is null, "El trabajador debe pertenecer a la planificación");
    await Execute(connection, $"UPDATE dbo.TrabajadorHYT SET CuentaInterbancaria='00012345678901230001' WHERE TrabajadorId={workerId};");
    Check((await payroll.ReceiptAsync(actor, planId, workerId, default))?.CuentaUltimos4 == "4567",
        "Un cambio en el maestro no reemplaza el destino registrado en el pago");
    await Execute(connection, $"UPDATE dbo.TrabajadorHYT SET CuentaInterbancaria='00012345678901234567' WHERE TrabajadorId={workerId};");
    await Execute(connection, $"UPDATE dbo.PlanPagoDetalleHYT SET AbonoCapturado=0 WHERE PlanId={planId} AND TrabajadorId={workerId};");
    Check((await payroll.ReceiptAsync(actor, planId, workerId, default))?.CuentaUltimos4 == "4567",
        "El pago histórico usa el destino registrado si no se editó después del abono");
    await Execute(connection, $$"""
        BEGIN TRANSACTION;
        DECLARE @Evento UNIQUEIDENTIFIER = NEWID();
        EXEC dbo.spu_RegistrarAuditoria N'{{actor}}', @Evento, N'TrabajadorHYT', N'{{workerId}}', N'MODIFICAR',
            @CambiosJson=N'{"ActualizoCuenta":true}';
        COMMIT TRANSACTION;
        """);
    Check((await payroll.ReceiptAsync(actor, planId, workerId, default))?.CuentaUltimos4 is null,
        "El pago histórico con una edición bancaria posterior no puede certificar la cuenta");
    await Execute(connection, $"UPDATE dbo.PlanPagoDetalleHYT SET AbonoCapturado=1 WHERE PlanId={planId} AND TrabajadorId={workerId};");
    var planAccount = await payroll.AccountAsync(actor, workerId, new(2026, 11, 1), default);
    Check(confirmedPlan.FechaPago == reentryDate && confirmedPlan.ReferenciaPago == "TRANSFERENCIA-PLAN" &&
        planAccount!.Movimientos.Single(row => row.Referencia == "TRANSFERENCIA-PLAN").Importe == 375m &&
        Convert.ToInt32(await Scalar(connection, "SELECT COUNT(1) FROM dbo.MovimientoPersonalHYT WHERE Referencia = N'TRANSFERENCIA-PLAN';")) == 2,
        "La confirmación registra el neto por trabajador y queda disponible en el reporte");
    await ExpectFailure(() => payroll.SavePlanAsync(actor, "SEMANAL", planStart, confirmedPlan.VersionFila, planRows, default),
        "pagada y cerrada", "SQL bloquea la edición de una planificación pagada");
    await ExpectFailure(() => payroll.ReadBatchAsync(actor, planId, confirmedPlan.VersionFila!, "PLANILLA", default),
        "ya está pagada", "Telecrédito bloquea la descarga de un período pagado");

    var bcpCharge = new TelecreditAccount("C", "1911000152055", "PEN");
    Check(await payroll.GetChargeAccountAsync(actor, default) is null, "La cuenta de cargo empieza sin configurar");
    await payroll.SaveChargeAccountAsync(actor, bcpCharge, default);
    var configuredCharge = await payroll.GetChargeAccountAsync(actor, default);
    Check(configuredCharge is { TipoCuenta: "C", NumeroCuenta: "1911000152055", Moneda: "PEN", VersionFila.Length: 8 },
        "Configuración Telecrédito guarda cuenta y versión");
    await ExpectFailure(() => payroll.SaveChargeAccountAsync(actor, bcpCharge, default), "configuración cambió",
        "Telecrédito protege la configuración contra una edición concurrente");

    await payroll.SaveChargeAccountAsync(actor, bcpCharge with
    {
        NumeroCuenta = "1911000152155", Moneda = "USD", VersionFila = configuredCharge!.VersionFila
    }, default);
    var usdCharge = await payroll.GetChargeAccountAsync(actor, default);
    Check(usdCharge is { NumeroCuenta: "1911000152155", Moneda: "USD" },
        "Telecrédito guarda la moneda de una cuenta de cargo en dólares");
    var usdBatch = new TelecreditBatch(1, usdCharge, []);
    Check(Telecredit.Generate(usdBatch, "PLANILLA", new(2027, 5, 1), new(2027, 5, 1), "PLANILLA", false)
        .Errors.Any(error => error.Contains("esta planilla en soles")),
        "Telecrédito informa que la cuenta en dólares es incompatible con una planilla en soles");
    await payroll.SaveChargeAccountAsync(actor, bcpCharge with { VersionFila = usdCharge!.VersionFila }, default);

    var bcpStart = new DateOnly(2027, 5, 1);
    var bcpWorker = await workers.SaveWorkerAsync(actor, new(null, "00000042", "Texto anterior", "PLANILLA",
        bcpStart, true, null, true, "BCP", "1910008791097",
        PaySettings: new(null, null, null, null, "MENSUAL"), UpdateCci: true,
        Telecredit: new("1", null, "C", "PEN"), UpdateTelecreditAccount: true,
        GivenNames: "Ana María", Surnames: "Pérez Ñahui"), default);
    var splitWorker = (await workers.WorkersAsync(actor, bcpWorker, null, null, 1, default)).Single();
    Check(splitWorker is { GivenNames: "Ana María", Surnames: "Pérez Ñahui", Name: "Pérez Ñahui Ana María" }
        && (await workers.WorkersAsync(actor, null, "Ana María Pérez Ñahui", null, 1, default)).Single().Id == bcpWorker,
        "La ficha guarda nombres y apellidos separados y el listado encuentra ambos órdenes");
    var externalBcp = await workers.SaveWorkerAsync(actor, new(null, "001ABC", "López Díaz", "EXTERNO",
        bcpStart, true, null, true, "Interbank", null, PaySettings: new(null, null, null, null, "MENSUAL"),
        Cci: "00963200000380987111", UpdateCci: true,
        Telecredit: new("3", "002XYZ", null, "PEN"), UpdateTelecreditAccount: true), default);
    var savedExternalBcp = (await workers.WorkersAsync(actor, externalBcp, null, null, 1, default)).Single();
    Check(savedExternalBcp.Document == "001ABC" && savedExternalBcp.Account is null
        && savedExternalBcp.Cci == "00963200000380987111" && savedExternalBcp.Telecredit?.Document == "002XYZ",
        "El registro histórico conserva el documento alternativo y permite CCI sin cuenta local");

    var bcpPlanId = await payroll.SavePlanAsync(actor, "MENSUAL", bcpStart, null, [
        new() { TrabajadorId = bcpWorker, Base = 400.10m, Descuento = 25m },
        new() { TrabajadorId = externalBcp, Base = 900.90m, Descuento = 76m }
    ], default);
    await workers.SaveWorkerAsync(actor, new(bcpWorker, splitWorker.Document, splitWorker.Name, splitWorker.Kind,
        bcpStart, true, splitWorker.Version, false, null, null, GivenNames: "Ana Lucía", Surnames: "Pérez Ñahui"), default);
    var bcpPlan = await payroll.PlanAsync(actor, "MENSUAL", bcpStart, default);
    Check(bcpPlan.Filas.Single(row => row.TrabajadorId == bcpWorker).Nombre == "Pérez Ñahui Ana Lucía",
        "La planificación pendiente refleja apellidos y nombres actualizados en la ficha");
    Check(bcpPlan.Filas.Single(row => row.TrabajadorId == externalBcp).Cuenta == "00963200000380987111",
        "La planificación toma el CCI del banco distinto a BCP sin tipo configurado");
    var salaryBatch = await payroll.ReadBatchAsync(actor, bcpPlanId, bcpPlan.VersionFila!, "PLANILLA", default);
    var feeBatch = await payroll.ReadBatchAsync(actor, bcpPlanId, bcpPlan.VersionFila!, "EXTERNO", default);
    Check(salaryBatch.Abonos?.Single() is { Documento: "00000042", Nombre: "Pérez Ñahui Ana Lucía", Neto: 375.10m }
        && feeBatch.Abonos?.Single() is { Documento: "001ABC", Neto: 824.90m }
        && (await payroll.PlanAsync(actor, "MENSUAL", bcpStart, default)).FechaPago is null,
        "Telecrédito separa los lotes, toma el documento principal y lee los netos sin registrar pagos");
    await ExpectFailure(() => payroll.ReadBatchAsync(actor, bcpPlanId, confirmedPlan.VersionFila!, "PLANILLA", default),
        "planificación cambió", "La exportación rechaza una versión obsoleta");
    var formatSample = salaryBatch with { Abonos = [salaryBatch.Abonos!.Single(), feeBatch.Abonos!.Single()] };
    var bcpFile = Telecredit.Generate(formatSample, "PLANILLA", bcpStart, bcpStart, "SUELDOS MAYO", false).File!;
    var bcpLines = System.Text.Encoding.ASCII.GetString(bcpFile.Bytes).Split("\r\n");
    Check(bcpLines.Length == 4 && bcpLines[0].Length == 113 && bcpLines[1].Length == 195 && bcpLines[2].Length == 195
        && bcpLines[0][1..7] == "000002" && bcpLines[0][41..58] == "00000000001200.00"
        && bcpLines[0][98..113] == "000001389930263" && bcpLines[1][23..31] == "00000042",
        "El TXT respeta el ancho fijo, los ceros iniciales, la suma y el total de control recalculado con el ejemplo BCP adaptado a soles");
    var badBcp = formatSample with { Abonos = [formatSample.Abonos![0] with { Cuenta = "123" }, formatSample.Abonos[1]] };
    Check(Telecredit.Generate(badBcp, "PLANILLA", bcpStart, bcpStart, "SUELDOS MAYO", false) is
        { File: null, Errors.Count: 1 }, "Una cuenta inválida bloquea la descarga de todo el lote");
    await payroll.SavePlanAsync(actor, "MENSUAL", bcpStart, bcpPlan.VersionFila, [
        new() { TrabajadorId = bcpWorker, Base = 400.10m, Descuento = 25m },
        new() { TrabajadorId = externalBcp, Base = 900.90m, Descuento = 76m, Incluido = false }
    ], default);
    var selectedPlan = await payroll.PlanAsync(actor, "MENSUAL", bcpStart, default);
    var selectedPayrollReport = await payroll.ReportPlanAsync(actor, "MENSUAL", bcpStart, default);
    var excludedBatch = await payroll.ReadBatchAsync(actor, bcpPlanId, selectedPlan.VersionFila!, "EXTERNO", default);
    Check(selectedPlan.Filas.Single(row => row.TrabajadorId == externalBcp) is { Incluido: false, Neto: 824.90m }
        && selectedPayrollReport.Filas.Single().TrabajadorId == bcpWorker && excludedBatch.Abonos is not { Length: > 0 },
        "Una exclusión guardada conserva los importes y retira al trabajador del reporte y de Telecrédito");

    var supplierId = Convert.ToInt64(await Scalar(connection, """
        EXEC dbo.spu_ProveedorHYT_Guardar N'sql-test-editor', '20000000001',
             N'Proveedor temporal', 1, @ActualizarCuenta = 1,
             @Banco = N'Banco temporal', @NumeroCuenta = N'0000012345',
             @CuentaInterbancaria = '00012345678901234567', @ActualizarCCI = 1,
             @CuentaDetracciones = '00012345678', @ActualizarCuentaDetracciones = 1;
        """));
    var supplierWithholding = (await payroll.SuppliersAsync(actor, supplierId, null, false, 1, default)).Single();
    Check(supplierWithholding.WithholdingAccount == "00012345678" &&
        (await payroll.SuppliersAsync(actor, null, "20000000001", false, 1, default)).Single().WithholdingAccount is null,
        "El maestro conserva los ceros de la cuenta de detracciones y limita su lectura a la ficha");
    var supplierUpdate = new SupplierInput(supplierId, supplierWithholding.TaxId, supplierWithholding.Name,
        supplierWithholding.Active, supplierWithholding.Version, false, null, null);
    await ExpectFailure(() => payroll.SaveSupplierAsync(actor,
        supplierUpdate with { WithholdingAccount = "001234567890", UpdateWithholdingAccount = true }, default),
        "once digitos", "SQL rechaza una cuenta de detracciones demasiado larga");
    await payroll.SaveSupplierAsync(actor, supplierUpdate, default);
    Check((await payroll.SuppliersAsync(actor, supplierId, null, false, 1, default)).Single() is
        { WithholdingAccount: "00012345678", Reference: null, PaymentDocument: null },
        "Una actualización anterior que omite la cuenta de detracciones la conserva");

    // Firma: FRANCO LARA - 04/12/2026 | Referencia libre y comprobante de pago del proveedor: guardado, búsqueda, auditoría y nombre mostrado.
    var currentSupplierVersion = (await payroll.SuppliersAsync(actor, supplierId, null, false, 1, default)).Single().Version;
    await ExpectFailure(() => payroll.SaveSupplierAsync(actor, supplierUpdate with
        { Version = currentSupplierVersion, PaymentDocument = "BOLETA" }, default),
        "comprobante de pago valido", "SQL rechaza un comprobante de pago fuera de la lista");
    await payroll.SaveSupplierAsync(actor, supplierUpdate with
    {
        Version = (await payroll.SuppliersAsync(actor, supplierId, null, false, 1, default)).Single().Version,
        Reference = "  Obra Lima  ", PaymentDocument = "RECIBO_HONORARIOS"
    }, default);
    var referencedSupplier = (await payroll.SuppliersAsync(actor, supplierId, null, false, 1, default)).Single();
    Check(referencedSupplier is { Name: "Proveedor temporal", Reference: "Obra Lima", PaymentDocument: "RECIBO_HONORARIOS",
            DisplayName: "Proveedor temporal (Obra Lima)", WithholdingAccount: "00012345678" } &&
        (await payroll.SuppliersAsync(actor, null, "Obra Lima", false, 1, default)).Single().Id == supplierId,
        "El maestro guarda la referencia sin espacios, el comprobante de pago y busca por referencia");
    Check(Convert.ToString(await Scalar(connection, $"""
        SELECT TOP (1) CambiosJson FROM dbo.EventoAuditoria
        WHERE Entidad = N'ProveedorHYT' AND RegistroId = N'{supplierId}' ORDER BY EventoId DESC;
        """))!.Contains("RECIBO_HONORARIOS", StringComparison.Ordinal),
        "La auditoría del proveedor registra el comprobante de pago");
    await payroll.SaveSupplierAsync(actor, supplierUpdate with
    {
        Version = referencedSupplier.Version, Reference = "   ", PaymentDocument = "FACTURA"
    }, default);
    Check((await payroll.SuppliersAsync(actor, supplierId, null, false, 1, default)).Single() is
        { Reference: null, PaymentDocument: "FACTURA", DisplayName: "Proveedor temporal" },
        "Una referencia en blanco se guarda vacía y el nombre mostrado queda sin paréntesis");
    await payroll.SaveSupplierAsync(actor, supplierUpdate with
    {
        Version = (await payroll.SuppliersAsync(actor, supplierId, null, false, 1, default)).Single().Version,
        Reference = "Obra Lima", PaymentDocument = "FACTURA"
    }, default);
    var costOperation = Guid.NewGuid();
    var costSql = $"""
        EXEC dbo.spu_CostoProveedor_Registrar N'{actor}', '{costOperation}',
             {budget.BudgetId}, {supplierId}, N'Instalación eléctrica', 1200, N'PEN';
        """;
    var costId = Convert.ToInt64(await Scalar(connection, costSql));
    var bankPaymentsFilter = new SupplierCostFilters(null, null, "TODOS", null, IncludeBankDetails: true);
    var bankPaymentRow = (await payroll.CostsAsync(actor, null, supplierId, null, false, 1, default, bankPaymentsFilter)).Single();
    Check(bankPaymentRow.Bank == "Banco temporal" && bankPaymentRow.Account == "0000012345" &&
        (await payroll.CostsAsync(actor, null, supplierId, null, false, 1, default)).Single().Account is null,
        "SQL devuelve banco y cuenta del proveedor solo cuando el listado los solicita");
    Check(Convert.ToInt64(await Scalar(connection, costSql)) == costId, "Reintento del costo conserva su identificador");
    var paymentOperation = Guid.NewGuid();
    var paymentSql = $"""
        EXEC dbo.spu_PagoProveedor_Registrar N'{actor}', '{paymentOperation}',
             {costId}, 500, '20261109', N'ABONO-1';
        """;
    var paymentId = Convert.ToInt64(await Scalar(connection, paymentSql));
    Check(Convert.ToInt64(await Scalar(connection, paymentSql)) == paymentId, "Reintento del abono no duplica el pago");
    await ExpectFailure(() => Execute(connection, paymentSql.Replace(", 500,", ", 501,")),
        "otros datos", "Rechaza el mismo identificador con otro importe");
    await ExpectFailure(() => Execute(connection, $"""
        EXEC dbo.spu_PagoProveedor_Registrar N'{actor}', '{Guid.NewGuid()}',
             {costId}, 701, '20261109', N'SOBREPAGO';
        """), "excede", "Rechaza el pago superior al saldo");

    async Task CheckSupplierBalance(decimal? expected)
    {
        await using var command = new SqlCommand($"""
            EXEC dbo.spu_CostoProveedor_Listar N'{actor}', @CostoProveedorId={costId}, @SoloPendientes=1;
            """, connection);
        await using var reader = await command.ExecuteReaderAsync();
        var found = await reader.ReadAsync();
        Check(expected is null ? !found : found && reader.GetDecimal(reader.GetOrdinal("Pendiente")) == expected,
            expected is null ? "El costo pagado desaparece de los pendientes" : "El abono deja S/ 700 pendientes");
    }
    await CheckSupplierBalance(700);
    await Execute(connection, $"""
        EXEC dbo.spu_PagoProveedor_Registrar N'{actor}', '{Guid.NewGuid()}',
             {costId}, 700, '20261109', N'ABONO-2';
        """);
    await CheckSupplierBalance(null);
    await using (var command = new SqlCommand($"EXEC dbo.spu_PagoProveedor_Listar N'{actor}', {costId};", connection))
    await using (var reader = await command.ExecuteReaderAsync())
    {
        Check(await reader.ReadAsync() && reader.GetInt64(reader.GetOrdinal("Total")) == 2,
            "El historial conserva los dos abonos");
    }
    var concurrentCostId = await payroll.SaveCostAsync(actor,
        new(Guid.NewGuid(), budget.BudgetId, supplierId, "Costo para abonos concurrentes", 700m, "PEN", null), default);
    var paymentGate = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
    async Task<bool> TryConcurrentPayment(string reference)
    {
        await paymentGate.Task;
        try
        {
            await payroll.SavePaymentAsync(actor,
                new(Guid.NewGuid(), concurrentCostId, 500m, new(2026, 11, 9), reference,
                    "SEMANAL", new(2026, 11, 2), new(2026, 11, 8)), default);
            return true;
        }
        catch (SqlException error) when (error.Message == "El importe excede el saldo pendiente.")
        {
            return false;
        }
    }
    var competingPayments = new[] { TryConcurrentPayment("CONCURRENTE-1"), TryConcurrentPayment("CONCURRENTE-2") };
    paymentGate.SetResult();
    var paymentOutcomes = await Task.WhenAll(competingPayments);
    var remainingCost = (await payroll.CostsAsync(actor, null, null, concurrentCostId, true, 1, default)).Single();
    var savedPayments = await payroll.PaymentsAsync(actor, concurrentCostId, 1, default);
    Check(paymentOutcomes.Count(success => success) == 1 && remainingCost.Balance == 200m && savedPayments.Single().Amount == 500m,
        "Dos abonos concurrentes dejan un único pago y un saldo de S/ 200");
    Check(savedPayments.Single() is { Frequency: "SEMANAL", PeriodFrom.Day: 2, PeriodTo.Day: 8 },
        "El historial conserva la frecuencia y el período de cobertura");
    var optionalCoveragePayment = Guid.NewGuid();
    await payroll.SavePaymentAsync(actor,
        new(optionalCoveragePayment, concurrentCostId, 1m, new(2026, 11, 9), "SIN-COBERTURA",
            "MENSUAL", null, null), default);
    Check((await payroll.PaymentsAsync(actor, concurrentCostId, 1, default))
        .Single(row => row.Reference == "SIN-COBERTURA") is { Frequency: "MENSUAL", PeriodFrom: null, PeriodTo: null },
        "Un pago de proveedor conserva su frecuencia sin fechas de cobertura");
    var monthlySuppliers = await payroll.ReportAsync(actor, new(2026, 11, 1), supplierId, budget.BudgetId, default);
    var costDate = DateOnly.FromDateTime(remainingCost.CostDate!.Value);
    var filteredPending = await payroll.CostsAsync(actor, null, null, null, false, 1, default,
        new(costDate, costDate, "PENDIENTES", "abonos concurrentes"));
    var filteredPaid = await payroll.CostsAsync(actor, null, null, null, false, 1, default,
        new(costDate, costDate, "PAGADOS", "Instalacion electrica"));
    var outsideRange = await payroll.CostsAsync(actor, null, null, null, false, 1, default,
        new(costDate.AddDays(-1), costDate.AddDays(-1), "TODOS", "Proveedor temporal"));
    Check(filteredPending.Single().Id == concurrentCostId && filteredPaid.Single().Id == costId && outsideRange.Count == 0,
        "Pagos filtra fechas inclusivas, estado y concepto sin exigir tildes");
    Check(monthlySuppliers.Proveedores.Single() is { MonedaCodigo: "PEN", Costo: 1900m, PagadoMes: 1701m, Pendiente: 199m },
        "El reporte mensual de proveedores concilia por presupuesto y moneda");

    await ExpectFailure(() => payroll.CancelPaymentAsync(actor, concurrentCostId, paymentId, "Costo equivocado", default),
        "no pertenece", "SQL rechaza anular un pago que pertenece a otro costo");
    await Task.WhenAll(
        payroll.CancelPaymentAsync(actor, costId, paymentId, "Abono incorrecto", default),
        payroll.CancelPaymentAsync(actor, costId, paymentId, "Abono incorrecto", default));
    var costAfterCancellation = (await payroll.CostsAsync(actor, null, null, costId, false, 1, default)).Single();
    var cancelledPayment = (await payroll.PaymentsAsync(actor, costId, 1, default, paymentId)).Single();
    Check(costAfterCancellation.Balance == 500m && costAfterCancellation.Status == "PARCIAL" &&
        cancelledPayment.CancelledAt.HasValue && cancelledPayment.CancellationReason == "Abono incorrecto",
        "SQL anula el abono una vez y reabre el saldo sin borrar el historial");
    Check(Convert.ToInt64(await Scalar(connection,
        $"SELECT COUNT_BIG(1) FROM dbo.EventoAuditoria WHERE Entidad=N'PagoProveedorHYT' AND RegistroId=N'{paymentId}' AND Accion=N'ANULAR'")) == 1,
        "Dos solicitudes de anulación generan un solo evento de auditoría");
    var supplierReportAfterCancellation = await payroll.ReportAsync(actor, new(2026, 11, 1), supplierId, budget.BudgetId, default);
    Check(supplierReportAfterCancellation.Proveedores.Single() is { PagadoMes: 1201m, Pendiente: 699m },
        "El reporte mensual excluye el abono anulado de los totales");
    Check(supplierReportAfterCancellation.Proveedores.Single().NombreProveedor == "Proveedor temporal (Obra Lima)" &&
        (await payroll.CostsAsync(actor, null, supplierId, null, false, 1, default)).All(row => row.SupplierDisplayName == "Proveedor temporal (Obra Lima)") &&
        (await payroll.CostsAsync(actor, null, null, null, false, 1, default, new(null, null, "TODOS", "Obra Lima"))).Any(row => row.SupplierId == supplierId),
        "El reporte mensual y los trabajos de proveedores muestran y buscan la referencia del proveedor");
    await ExpectFailure(() => Execute(connection, paymentSql), "ya fue anulado", "Reintentar la operación original no reactiva el abono");

    await Execute(connection, "DELETE FROM dbo.RolPermiso WHERE RoleId = N'HYT-ADMIN' AND CodigoPermiso = N'PROVEEDORES.CUENTA';");
    await using (var command = new SqlCommand($"EXEC dbo.spu_ProveedorHYT_Listar N'{actor}', {supplierId};", connection))
    await using (var reader = await command.ExecuteReaderAsync())
    {
        Check(await reader.ReadAsync() && reader.IsDBNull(reader.GetOrdinal("NumeroCuenta"))
            && reader.IsDBNull(reader.GetOrdinal("CuentaInterbancaria"))
            && reader.IsDBNull(reader.GetOrdinal("CuentaDetracciones"))
            && reader.GetString(reader.GetOrdinal("CuentaEnmascarada")) == "****2345",
            "La ficha oculta el número completo cuando falta el permiso bancario");
    }
    Check((await payroll.CostsAsync(actor, null, supplierId, null, false, 1, default, bankPaymentsFilter))
        .All(row => row.Account is null && row.Bank is null), "SQL protege banco y cuenta del listado de pagos sin permiso");
    Check(budget.Number == "PS 000001" && budget.RevisionNumber == 1 && Convert.ToString(await Scalar(connection,"SELECT NumeroInterno FROM dbo.Presupuesto WHERE PresupuestoId=1"))=="PPTO-1", "Numeración interna y primera revisión");
    Check(Convert.ToString(await Scalar(connection,$"SELECT TiendaCodigo FROM dbo.PresupuestoRevision WHERE RevisionId={budget.RevisionId}"))=="T1"&&Convert.ToString(await Scalar(connection,$"SELECT CentroSAPFICO FROM dbo.PresupuestoPartida WHERE RevisionId={budget.RevisionId}"))=="F001","Código de tienda y centro FICO se recuperan de datos reales");
    Check(Convert.ToDecimal(await Scalar(connection,$"SELECT Total FROM dbo.PresupuestoRevision WHERE RevisionId={budget.RevisionId}")) == 236m, "Totales reales calculados en SQL a dos decimales");
    await ExpectFailure(() => Save(connection,Payload([Manual(quantity:1.001m)])), "dos decimales", "Rechaza cantidades con tres decimales");
    await ExpectFailure(() => Save(connection,Payload([Manual()],store:2)), "cliente y tienda", "Rechaza tienda ajena al cliente");
    var previous = budget;
    budget = await Save(connection,Payload([Manual(150)],description:"Descripción actualizada"),budget);
    await ExpectFailure(() => Save(connection,Payload([Manual()]),previous), "cambió", "Rechaza guardado con versiones anteriores");
    Check(Convert.ToDecimal(await Scalar(connection,$"SELECT Total FROM dbo.PresupuestoRevision WHERE RevisionId={budget.RevisionId}")) == 354m, "Guardado concurrente fallido no modifica importes");
    budget = await State(connection,budget,"ENVIADO");
    await ExpectFailure(() => Save(connection,Payload([Manual()]),budget), "Edita solo", "Revisión enviada no permite editar contenido");
    var copy = await Save(connection,Payload([Manual(200)],description:"Nueva revisión"),budget,true);
    Check(copy.RevisionNumber == 2 && copy.RevisionId != budget.RevisionId, "Nueva revisión mantiene la anterior");
    Check(Convert.ToString(await Scalar(connection,$"SELECT DescripcionTrabajo FROM dbo.PresupuestoRevision WHERE RevisionId={budget.RevisionId}")) == "Descripción actualizada", "Descripción histórica conservada por revisión");
    Check(Convert.ToDecimal(await Scalar(connection,$"SELECT Total FROM dbo.PresupuestoRevision WHERE RevisionId={budget.RevisionId}")) == 354m, "Nueva revisión no recalcula la enviada");
    copy = await State(connection,copy,"ENVIADO");
    await ExpectFailure(() => State(connection,copy,"APROBADO"), "Solo puedes marcar", "No se permite aceptar un presupuesto manualmente");
    Check(await Scalar(connection,$"SELECT FechaEnvio FROM dbo.PresupuestoRevision WHERE RevisionId={copy.RevisionId}") is DateTime delivery && delivery.Date == new DateTime(2026,11,3), "Enviada conserva la fecha digitada");
    var source = new { OrigenPrecio = "TARIFARIO", PartidaTarifarioId = 1, Cantidad = 2, PrecioManual = 999, CodigoMonedaOrigen = "USD" };
    var tariffBudget = await Save(connection,Payload([source]));
    Check(Convert.ToDecimal(await Scalar(connection,$"SELECT Total FROM dbo.PresupuestoRevision WHERE RevisionId={tariffBudget.RevisionId}")) == 236m, "Tarifa usa precio de servidor e ignora precio y moneda manipulados");
    var dollar = await Save(connection,Payload([source],"USD"));
    Check(await Scalar(connection,$"SELECT Total FROM dbo.PresupuestoRevision WHERE RevisionId={dollar.RevisionId}") is DBNull, "USD sin precio permanece NULL");
    await ExpectFailure(() => State(connection,dollar,"ENVIADO"), "Completa las partidas", "No envía presupuesto con precios pendientes");
    await ExpectFailure(() => Save(connection,Payload([Manual(currency:"USD")],"USD"),tariffBudget), "revalorización", "Cambio de moneda exige confirmación explícita");
    var dollarsRevalued = await Save(connection,Payload([Manual(50,"USD")],"USD",revalue:true),tariffBudget);
    Check(Convert.ToDecimal(await Scalar(connection,$"SELECT Total FROM dbo.PresupuestoRevision WHERE RevisionId={dollarsRevalued.RevisionId}")) == 118m, "Revalorización manual USD recalcula sin conversión cambiaria");
    var gross = await Save(connection,Payload([Manual(118)],tax:"CON_IGV"));
    Check(Convert.ToDecimal(await Scalar(connection,$"SELECT Total FROM dbo.PresupuestoRevision WHERE RevisionId={gross.RevisionId}")) == 278.48m, "Conversión SIN IGV a CON IGV usa unitario de dos decimales");
    Check(Convert.ToInt64(await Scalar(connection,"SELECT COUNT_BIG(1) FROM dbo.EventoAuditoria WHERE Entidad IN (N'Presupuesto',N'PresupuestoRevision')")) >= 15, "Guardados y transiciones tienen auditoría persistida");
    var repository = new GestionServicios.Infrastructure.Budgets.SqlBudgetRepository(new GestionServicios.Infrastructure.SqlConnectionFactory(localConnection+"Initial Catalog="+testDatabase+";"));
    var listed = await repository.ListAsync(actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),null,1,null,CancellationToken.None);
    Check(listed.Total == 4 && listed.Rows.Count == 4 && listed.Rows.Any(row=>row.Total is null), "Repositorio ADO.NET mapea listado y totales incompletos reales");
    var recovered = await repository.GetAsync(actor,budget.BudgetId,budget.RevisionId,1,CancellationToken.None);
    Check(recovered is not null && recovered.Revision.GetProperty("Total").GetDecimal()==354m && recovered.Audit.Count>0, "Repositorio recupera snapshot histórico y eventos reales");
    var choices = await repository.TariffsAsync(actor,1,new DateOnly(2026,11,3),"USD",null,1,CancellationToken.None);
    Check(choices.Total==1 && choices.Rows[0].Price is null && choices.Rows[0].InternalCode=="0001-A", "Ayuda ADO.NET conserva ceros y precio USD ausente");
    var defaults=await repository.DefaultsAsync(actor,new DateOnly(2026,11,3),1,1,CancellationToken.None);
    Check(defaults.GetProperty("Tasa").GetProperty("Valor").GetDecimal()==0.18m&&defaults.GetProperty("Tienda").GetProperty("Nombre").GetString()=="Tienda original", "Datos iniciales reales devuelven tasa y tienda del cliente");
    var companyRepository=new GestionServicios.Infrastructure.Maintenance.SqlCompanySettingsRepository(new GestionServicios.Infrastructure.SqlConnectionFactory(localConnection+"Initial Catalog="+testDatabase+";"));
    var company=await companyRepository.GetAsync(actor,1,CancellationToken.None);
    var companyPayload=JsonSerializer.Serialize(new {Ruc="00000000000",RazonSocial="HYT DATOS NUEVOS",Direccion="Dirección nueva",NombreFirmante="Firmante",CargoFirmante="Comercial"});
    await companyRepository.SaveAsync(actor,companyPayload,Convert.FromBase64String(company!.Text("VersionFila")),CancellationToken.None);
    var companyUpdated=await companyRepository.GetAsync(actor,1,CancellationToken.None);
    Check(companyUpdated?.Text("RazonSocial")=="HYT DATOS NUEVOS"&&companyUpdated.AuditCount==1,"Datos HYT se actualizan con auditoría real");
    await ExpectDomainFailure(()=>companyRepository.SaveAsync(actor,companyPayload,Convert.FromBase64String(company.Text("VersionFila")),CancellationToken.None),"cambió","Configuración rechaza versión anterior");
    Check(Convert.ToString(await Scalar(connection,$"SELECT JSON_VALUE(EmpresaSnapshotJson,'$.RazonSocial') FROM dbo.PresupuestoRevision WHERE RevisionId={budget.RevisionId}"))=="HYT PRUEBA AISLADA","Cambiar datos HYT no reescribe la empresa de revisiones históricas");
    var fromRepository = await repository.SaveAsync(actor,JsonSerializer.Serialize(Payload([Manual(10)])),null,false,CancellationToken.None);
    await repository.ChangeStateAsync(actor,fromRepository,"ENVIADO",new DateOnly(2026,11,3),"Responsable de prueba","Envío al cliente",CancellationToken.None,new TimeOnly(14,35));
    var sentRecord = await repository.GetAsync(actor,fromRepository.BudgetId,null,1,CancellationToken.None);
    Check(sentRecord!.Revision.GetProperty("HoraEnvio").GetString()=="14:35:00","La hora de envío digitada se guarda y se recupera sin conversión horaria");
    var sent = await repository.GetAsync(actor,fromRepository.BudgetId,null,1,CancellationToken.None);
    Check(sent?.Revision.GetProperty("Estado").GetString()=="ENVIADO" && sent.Audit.Any(item=>item.EventDate==new DateOnly(2026,11,3) && item.Reason=="Envío al cliente"), "La auditoría conserva la observación indicada y la fecha de evento sin desfase horario");
    var printVersion=Convert.FromBase64String(GestionServicios.Application.Budgets.BudgetRecord.Text(sent!.Revision,"VersionFila"));
    foreach (var format in new[] { "NUEVO", "ANTERIOR" })
        await repository.RegisterPrintAsync(actor,fromRepository.RevisionId,printVersion,format,"HYT-2026.1",default);
    Check(Convert.ToInt32(await Scalar(connection,"SELECT COUNT(1) FROM sys.tables WHERE name=N'ImpresionPresupuesto'"))==0,"La instalación no conserva documentos impresos");
    await ExpectDomainFailure(()=>repository.RegisterPrintAsync(actor,fromRepository.RevisionId,fromRepository.RevisionVersion,"NUEVO","HYT-2026.1",default),"cambió","Generación rechaza revisión cambiada durante el renderizado");
    Check(Convert.ToInt64(await Scalar(connection,$"SELECT COUNT_BIG(1) FROM dbo.EventoAuditoria WHERE Entidad=N'PresupuestoRevision' AND RegistroId=N'{fromRepository.RevisionId}' AND Accion=N'GENERAR_IMPRESION'"))==2,"Cada generación queda auditada en la revisión");
    await Execute(connection,"""
        INSERT INTO dbo.AspNetUsers (Id,Nombres,Activo) VALUES (N'sql-test-budget-only',N'Solo presupuesto',1);
        INSERT INTO dbo.AspNetRoles (Id,Name,NormalizedName) VALUES (N'sql-test-budget-role',N'Solo consulta presupuesto',N'SOLO_CONSULTA_PRESUPUESTO');
        INSERT INTO dbo.AspNetUserRoles (UserId,RoleId) VALUES (N'sql-test-budget-only',N'sql-test-budget-role');
        INSERT INTO dbo.RolPermiso (RoleId,CodigoPermiso) VALUES (N'sql-test-budget-role',N'PRESUPUESTOS.CONSULTAR');
        """);
    await ExpectDomainFailure(()=>repository.RegisterPrintAsync("sql-test-budget-only",fromRepository.RevisionId,printVersion,"NUEVO","HYT-2026.1",default),"permiso","SQL impide generar impresiones sin permiso de reportes");
    await ExpectFailure(() => payroll.ReceiptAsync("sql-test-budget-only", planId, workerId, default),
        "permiso", "SQL exige el permiso de consulta de planificación para obtener una constancia");
    var historicalSource = await Save(connection,Payload([source]));
    var originalLineId = Convert.ToInt64(await Scalar(connection,$"SELECT PartidaId FROM dbo.PresupuestoPartida WHERE RevisionId={historicalSource.RevisionId}"));
    await Execute(connection,"UPDATE dbo.ServicioMaterial SET Activo=0,Descripcion=N'Descripción posterior' WHERE MaterialId=1;");
    historicalSource = await Save(connection,Payload([new { PartidaId=originalLineId,OrigenPrecio="TARIFARIO",PartidaTarifarioId=1,Cantidad=3 }]),historicalSource);
    Check(Convert.ToString(await Scalar(connection,$"SELECT Descripcion FROM dbo.PresupuestoPartida WHERE RevisionId={historicalSource.RevisionId}"))=="Material original" &&
        Convert.ToDecimal(await Scalar(connection,$"SELECT Total FROM dbo.PresupuestoRevision WHERE RevisionId={historicalSource.RevisionId}"))==354m, "Edición conserva referencia y descripción histórica de material desactivado");
    await Execute(connection,"DELETE FROM dbo.ConfiguracionHYT WHERE Id=1;");
    var withoutCompany = await Save(connection,Payload([Manual(10)]));
    await ExpectFailure(()=>State(connection,withoutCompany,"ENVIADO"),"Configura los datos de HYT","Permite preparar borrador sin empresa configurada y bloquea su envío");
    await companyRepository.SaveAsync(actor,companyPayload,null,CancellationToken.None);
    Check((await companyRepository.GetAsync(actor,1,CancellationToken.None))?.Text("RazonSocial")=="HYT DATOS NUEVOS","Configuración corporativa permite el registro inicial único");
    await Execute(connection,"""
        INSERT INTO dbo.Tarifario (Codigo,Nombre,ClienteId,UsuarioRegistro) VALUES (N'TAR2',N'Tarifa cliente ajeno',2,N'sql-test-editor');
        INSERT INTO dbo.TarifarioVersion (TarifarioId,NumeroVersion,CodigoMonedaPredeterminada,CodigoTipoIGVPredeterminado,Estado,UsuarioRegistro) VALUES (2,1,N'PEN',N'SIN_IGV',N'VIGENTE',N'sql-test-editor');
        INSERT INTO dbo.TarifarioPartida (VersionId,MaterialId,CodigoMoneda,CodigoTipoIGV,PrecioPEN,UsuarioRegistro) VALUES (2,1,N'PEN',N'SIN_IGV',10,N'sql-test-editor');
        """);
    await ExpectFailure(()=>Save(connection,Payload([new {OrigenPrecio="MANUAL",PartidaTarifarioId=2,Descripcion="Servicio",Unidad="UND",Cantidad=1,PrecioManual=10,CodigoMonedaOrigen="PEN",CodigoTipoIGVOrigen="SIN_IGV",MotivoPrecioManual="Acordado"}])),"no corresponde al material o cliente","Precio manual no puede referenciar tarifario privado de otro cliente");
    var emergency = await Save(connection,Payload([Manual()]));
    var guideOperation=Guid.NewGuid();
    var guidePayload=new {FechaActa="2026-11-03",NumeroActa="GUIA-0007B",Observacion="Emergencia sin OC"};
    var guideId=await SaveDocument(connection,"GUIA",emergency.BudgetId,emergency.HeaderVersion,guidePayload,guideOperation);
    Check(guideId>0&&Convert.ToString(await Scalar(connection,$"""
        SELECT flujo.Estado
        FROM dbo.PresupuestoRevision AS r
        CROSS APPLY dbo.fn_Presupuesto_Estado(r.PresupuestoId,r.Estado,r.FechaEnvio) AS flujo
        WHERE r.RevisionId={emergency.RevisionId} AND r.FechaEnvio IS NULL;
        """))=="BORRADOR","La guía puede registrarse antes del envío sin cambiar el estado Registrado");
    Check(await SaveDocument(connection,"GUIA",emergency.BudgetId,emergency.HeaderVersion,guidePayload,guideOperation)==guideId,"Reintento de guía es idempotente con versión original");
    Check(Convert.ToString(await Scalar(connection,$"SELECT NumeroActa FROM dbo.GuiaConformidad WHERE GuiaId={guideId}"))=="GUIA-0007B","Guía conserva número alfanumérico y ceros");
    Check(Convert.ToInt64(await Scalar(connection,$"SELECT COUNT_BIG(1) FROM dbo.EventoAuditoria WHERE Entidad=N'GuiaConformidad' AND RegistroId=N'{guideId}'"))==1,"Reintento no duplica auditoría de creación");
    emergency=emergency with {HeaderVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={emergency.BudgetId}"))!};
    emergency=await State(connection,emergency,"ENVIADO");
    Check(Convert.ToInt32(await Scalar(connection,$"""
        SELECT COUNT(1)
        FROM dbo.PresupuestoRevision AS r
        CROSS APPLY dbo.fn_Presupuesto_Estado(r.PresupuestoId,r.Estado,r.FechaEnvio) AS flujo
        WHERE r.RevisionId={emergency.RevisionId} AND r.FechaEnvio IS NOT NULL
            AND r.FechaAprobacion IS NULL AND r.Estado=N'ENVIADO' AND flujo.Estado=N'ENVIADO';
        """))==1,"Confirmar el envío con una guía previa deja el presupuesto en Enviada");
    var emergencyVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={emergency.BudgetId}"))!;
    try { await SaveDocument(connection,"GUIA",emergency.BudgetId,emergencyVersion,guidePayload,Guid.NewGuid()); throw new InvalidOperationException("Guía duplicada aceptada."); }
    catch(SqlException) { Check(true,"Segunda guía del mismo presupuesto es rechazada"); }
    var invitation=await Save(connection,Payload([Manual()],attention:"INVITACION"));
    var ocPayload=new {RevisionId=invitation.RevisionId,NumeroOCCliente="OC-000A/01",Posicion="010",Cantidad=12.50m,FechaEmisionOC="2026-11-01",FechaRecepcionOC="2026-11-03",Observacion="Servicio de prueba",Importe=236m};
    await ExpectFailure(() => SaveDocument(connection,"OC",invitation.BudgetId,invitation.HeaderVersion,ocPayload,Guid.NewGuid()),
        "Enviada", "OC bloqueada antes de registrar el envío");
    invitation=await State(connection,invitation,"ENVIADO");
    await ExpectFailure(() => SaveDocument(connection,"OC",invitation.BudgetId,invitation.HeaderVersion,ocPayload with { Observacion=" " },Guid.NewGuid()),
        "Completa la descripción","El alta SQL exige la descripción de la OC");
    await ExpectFailure(() => SaveDocument(connection,"OC",invitation.BudgetId,invitation.HeaderVersion,ocPayload with { Cantidad=12.345m },Guid.NewGuid()),
        "hasta dos decimales","El alta SQL rechaza cantidades de más de dos decimales");
    var ocId=await SaveDocument(connection,"OC",invitation.BudgetId,invitation.HeaderVersion,ocPayload,Guid.NewGuid());
    Check(ocId>0&&Convert.ToString(await Scalar(connection,$"SELECT NumeroOCCliente FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={ocId}"))=="OC-000A/01","OC conserva número externo alfanumérico después de aprobar invitación");
    Check(Convert.ToString(await Scalar(connection,$"SELECT Estado FROM dbo.PresupuestoRevision WHERE RevisionId={invitation.RevisionId}"))=="APROBADO","Registrar OC en invitación enviada acepta automáticamente el presupuesto");
    Check(Convert.ToInt64(await Scalar(connection,$"SELECT COUNT_BIG(1) FROM dbo.EventoAuditoria WHERE Entidad=N'PresupuestoRevision' AND RegistroId=N'{invitation.RevisionId}' AND EstadoNuevo=N'APROBADO' AND Motivo LIKE N'%automática%OC%'"))==1,"OC registra una aceptación auditada con origen documental");
    var parentVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={invitation.BudgetId}"))!;
    await ExpectFailure(()=>SaveDocument(connection,"OC",invitation.BudgetId,parentVersion,ocPayload,Guid.NewGuid()),"Ya existe","Un presupuesto no admite segunda OC");
    var ocVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={ocId}"))!;
    var confirmationPayload=new {FechaConfirmacion="2026-11-03",NumeroConfirmacion="ACEP-0002B",Observacion="Aceptación del cliente"};
    var confirmationOperation=Guid.NewGuid();
    await ExpectFailure(()=>SaveDocument(connection,"CONFIRMACION",ocId,ocVersion,confirmationPayload,confirmationOperation),
        "término de la ejecución","OC no puede confirmar antes de ejecutar");
    var inviteExecutionId=await SaveDocument(connection,"EJECUCION",invitation.BudgetId,parentVersion,
        new{Responsable="Técnico",FechaProgramada="2026-11-03",FechaInicioReal="2026-11-02",FechaTerminoReal="2026-11-03"},Guid.NewGuid());
    var confirmationId=await SaveDocument(connection,"CONFIRMACION",ocId,ocVersion,confirmationPayload,confirmationOperation);
    Check(confirmationId>0,"Confirmación del cliente se registra en su OC");
    Check(Convert.ToString(await Scalar(connection,$"SELECT Estado FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={ocId}"))=="TRABAJO_COMPLETADO","Confirmación se registra después de guardar el término de ejecución");
    Check(await SaveDocument(connection,"CONFIRMACION",ocId,ocVersion,confirmationPayload,confirmationOperation)==confirmationId&&Convert.ToInt64(await Scalar(connection,$"SELECT COUNT_BIG(1) FROM dbo.EventoAuditoria WHERE Entidad=N'OrdenCompraCliente' AND RegistroId=N'{ocId}' AND Accion=N'CAMBIAR_ESTADO_AUTOMATICO' AND EstadoAnterior=N'REGISTRADA' AND EstadoNuevo=N'TRABAJO_COMPLETADO' AND FechaEvento='20261103'"))==1,"Reintento de confirmación no duplica cambio automático auditado con fecha del cliente");
    ocVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={ocId}"))!;
    await ExpectFailure(()=>SaveDocument(connection,"CONFIRMACION",ocId,ocVersion,confirmationPayload,Guid.NewGuid()),"Ya existe","OC impide dos confirmaciones vigentes");
    foreach(var entry in new[]{(Code:"GUIA",Id:guideId),(Code:"OC",Id:ocId),(Code:"CONFIRMACION",Id:confirmationId)})
    {
        await using var getCommand=new SqlCommand("dbo.spu_Seguimiento"+entry.Code+"_Obtener",connection){CommandType=CommandType.StoredProcedure};
        getCommand.Parameters.AddWithValue("@UsuarioId",actor);getCommand.Parameters.AddWithValue("@Id",entry.Id);
        var json=Convert.ToString(await getCommand.ExecuteScalarAsync());
        using var document=JsonDocument.Parse(json!);
        Check(document.RootElement.GetProperty("Documento").ValueKind==JsonValueKind.Object,"Consulta SQL recupera contexto y documento "+entry.Code);
        await using var listCommand=new SqlCommand("dbo.spu_Seguimiento"+entry.Code+"_Listar",connection){CommandType=CommandType.StoredProcedure};
        listCommand.Parameters.AddWithValue("@UsuarioId",actor);listCommand.Parameters.AddWithValue("@Desde",DateTime.UtcNow.AddDays(-1));listCommand.Parameters.AddWithValue("@HastaExclusiva",DateTime.UtcNow.AddDays(1));
        using var rows=JsonDocument.Parse(Convert.ToString(await listCommand.ExecuteScalarAsync())!);
        Check(rows.RootElement.GetArrayLength()>0,"Listado SQL devuelve documento "+entry.Code);
    }
    var documents=new GestionServicios.Infrastructure.Followup.SqlDocumentRepository(new GestionServicios.Infrastructure.SqlConnectionFactory(localConnection+"Initial Catalog="+testDatabase+";"));
    var ocKind=GestionServicios.Application.Followup.DocumentKind.Resolve("oc-cliente");
    var orderDetails=await documents.GetAsync(ocKind,actor,ocId,null,1,CancellationToken.None);
    var savedOrder=orderDetails!.Data.GetProperty("Documento");
    Check(orderDetails.Data.GetProperty("TiendaCentroSAPFICO").GetString()=="F001",
        "La consulta de OC devuelve el FICO de la tienda para preparar la confirmación");
    Check(savedOrder.GetProperty("Cantidad").GetDecimal()==12.50m
        && savedOrder.GetProperty("FechaEmisionOC").GetString()==savedOrder.GetProperty("FechaRecepcionOC").GetString(),
        "La ficha SQL devuelve la cantidad y la emisión usa la fecha de llegada");
    var actualOc=await documents.GetAsync(ocKind,actor,ocId,null,1,CancellationToken.None);
    Check(actualOc is not null&&actualOc.Audit.Count==2&&actualOc.Data.GetProperty("Documento").GetProperty("NumeroOCCliente").GetString()=="OC-000A/01","Repositorio documental mapea ficha, contexto y auditoría reales");
    var actualPage=await documents.ListAsync(ocKind,actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),"OC-000A/01",1,null,true,CancellationToken.None);
    Check(actualPage.Total==1&&actualPage.Rows.Count==1,"Repositorio documental mapea listado y filtro de confirmación");
    var noConfirmation=await documents.ListAsync(ocKind,actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),null,1,null,false,CancellationToken.None);
    Check(noConfirmation.Total==0,"Filtro sin confirmar excluye OC con confirmación vigente");
    var executionKind=GestionServicios.Application.Followup.DocumentKind.Resolve("ejecucion");
    await SaveDocument(connection,"OC",emergency.BudgetId,emergencyVersion,
        new {RevisionId=emergency.RevisionId,NumeroOCCliente="OC-EMERGENCIA-GUIA",Posicion="010",FechaEmisionOC="2026-11-03",FechaRecepcionOC="2026-11-03",Observacion="Servicio de prueba"},Guid.NewGuid());
    emergencyVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={emergency.BudgetId}"))!;
    var execution=await documents.SaveAsync(executionKind,actor,emergency.BudgetId,emergencyVersion,JsonSerializer.Serialize(new{Responsable="Operaciones",FechaProgramada="2026-11-04"}),Guid.NewGuid(),null,null,CancellationToken.None);
    var executionRecord=await documents.GetAsync(executionKind,actor,execution.Id,null,1,CancellationToken.None);
    Check(executionRecord?.Data.GetProperty("Documento").GetProperty("EstadoDocumento").GetString()=="PENDIENTE","Repositorio guarda ejecución sin cambiar su estado automáticamente");
    await ExpectDomainFailure(()=>documents.GetAsync(ocKind,"sql-test-budget-only",ocId,null,1,CancellationToken.None),"permiso","Repositorio protege consulta documental con permisos SQL");
    var guideKind=GestionServicios.Application.Followup.DocumentKind.Resolve("guias");
    var attachmentOperation=Guid.NewGuid();
    var guideParent=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={emergency.BudgetId}"))!;
    var guideVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.GuiaConformidad WHERE GuiaId={guideId}"))!;
    var attachmentPayload=JsonSerializer.Serialize(new{FechaActa="2026-11-03",NumeroActa="GUIA-0007B",MotivoCambio="Adjuntar escaneado",Adjunto=new{NombreOriginal="Guía escaneada.pdf",ClaveAlmacenamiento="Guia/GUIA-0007B/"+attachmentOperation.ToString("N")+".pdf",TipoContenido="application/pdf",TamanoBytes=15,SHA256=new string('A',64)}});
    var attached=await documents.SaveAsync(guideKind,actor,emergency.BudgetId,guideParent,attachmentPayload,attachmentOperation,guideId,guideVersion,CancellationToken.None);
    var filesRepository=new GestionServicios.Infrastructure.Followup.SqlDocumentFileRepository(new GestionServicios.Infrastructure.SqlConnectionFactory(localConnection+"Initial Catalog="+testDatabase+";"));
    var file=await filesRepository.GetAsync(guideKind,actor,attached.FileId!.Value,CancellationToken.None);
    Check(file?.Metadata.NombreOriginal=="Guía escaneada.pdf","Adjunto SQL conserva nombre Unicode y metadatos vinculados");
    Check(await filesRepository.GetAsync(ocKind,actor,attached.FileId.Value,CancellationToken.None) is null,"Archivo de guía no se expone bajo ruta OC");
    await ExpectDomainFailure(()=>filesRepository.GetAsync(guideKind,"sql-test-budget-only",attached.FileId.Value,CancellationToken.None),"permiso","Adjunto requiere permiso específico del documento");
    var replayAttachment=await documents.SaveAsync(guideKind,actor,emergency.BudgetId,guideParent,attachmentPayload,attachmentOperation,guideId,guideVersion,CancellationToken.None);
    Check(replayAttachment.FileId==attached.FileId&&Convert.ToInt64(await Scalar(connection,$"SELECT COUNT_BIG(1) FROM dbo.EventoAuditoria WHERE Entidad=N'ArchivoAdjunto' AND RegistroId=N'{attached.FileId}' AND Accion=N'CREAR'"))==1,"Reintento con archivo no duplica metadatos ni auditoría");
    guideParent=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={emergency.BudgetId}"))!;
    guideVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.GuiaConformidad WHERE GuiaId={guideId}"))!;
    await documents.SaveAsync(guideKind,actor,emergency.BudgetId,guideParent,JsonSerializer.Serialize(new{FechaActa="2026-11-03",NumeroActa="GUIA-0007B",MotivoCambio="Escaneado reemplazado",RetirarAdjuntos=new[]{attached.FileId.Value}}),Guid.NewGuid(),guideId,guideVersion,CancellationToken.None);
    Check(await filesRepository.GetAsync(guideKind,actor,attached.FileId.Value,CancellationToken.None) is null,"Archivo retirado deja de estar disponible para visualización");
    Check(Convert.ToInt64(await Scalar(connection,$"SELECT COUNT_BIG(1) FROM dbo.EventoAuditoria WHERE Entidad=N'ArchivoAdjunto' AND RegistroId=N'{attached.FileId}' AND Accion=N'RETIRAR'"))==1,"Retiro de archivo conserva auditoría y motivo");
    async Task DocumentState(string key,long id,long parent,string next,string date="2026-11-03",Guid? operation=null,GestionServicios.Application.Followup.DocumentRecord? original=null)
    {
        var kind=GestionServicios.Application.Followup.DocumentKind.Resolve(key);
        original??=await documents.GetAsync(kind,actor,id,parent,1,CancellationToken.None);
        await using var command=new SqlCommand("dbo.spu_Seguimiento"+kind.Code+"_CambiarEstado",connection){CommandType=CommandType.StoredProcedure};
        command.Parameters.AddWithValue("@UsuarioId",actor);command.Parameters.AddWithValue("@CorrelacionId",operation??Guid.NewGuid());
        command.Parameters.AddWithValue("@Id",id);command.Parameters.AddWithValue("@PadreId",parent);
        command.Parameters.Add("@VersionPadre",SqlDbType.Binary,8).Value=Convert.FromBase64String(original!.Data.GetProperty("VersionPadre").GetString()!);
        command.Parameters.Add("@VersionOriginal",SqlDbType.Binary,8).Value=Convert.FromBase64String(original.Data.GetProperty("Documento").GetProperty("VersionFila").GetString()!);
        command.Parameters.AddWithValue("@NuevoEstado",next);command.Parameters.Add("@FechaEvento",SqlDbType.Date).Value=DateOnly.Parse(date).ToDateTime(TimeOnly.MinValue);
        command.Parameters.AddWithValue("@Responsable","Representante de prueba");command.Parameters.AddWithValue("@Motivo","Cambio documentado en prueba aislada");
        await command.ExecuteNonQueryAsync();
    }
    await DocumentState("ejecucion",execution.Id,emergency.BudgetId,"PROGRAMADA");
    await DocumentState("ejecucion",execution.Id,emergency.BudgetId,"EN_EJECUCION");
    await ExpectFailure(()=>DocumentState("ejecucion",execution.Id,emergency.BudgetId,"TERMINADA","2026-11-02"),"fecha de término","Trabajo no puede terminar antes de su inicio real");
    await DocumentState("ejecucion",execution.Id,emergency.BudgetId,"TERMINADA","2026-11-04");
    Check(Convert.ToString(await Scalar(connection,$"SELECT Estado FROM dbo.Ejecucion WHERE EjecucionId={execution.Id}"))=="TERMINADA","Emergencia termina la ejecución tras registrar su OC");
    await DocumentState("oc-cliente",ocId,invitation.BudgetId,"REGISTRADA");
    await DocumentState("oc-cliente",ocId,invitation.BudgetId,"TRABAJO_COMPLETADO");
    Check(Convert.ToString(await Scalar(connection,$"SELECT Estado FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={ocId}"))=="TRABAJO_COMPLETADO","Cambio manual admite confirmación vigente sin exigir ejecución terminada");
    await ExpectFailure(()=>DocumentState("oc-cliente",ocId,invitation.BudgetId,"CERRADA_OPERATIVAMENTE"),"ejecución terminada","Cierre operativo conserva requisito de ejecución terminada");
    await Execute(connection,$"UPDATE dbo.Ejecucion SET FechaInicioReal=NULL,FechaTerminoReal=NULL WHERE EjecucionId={inviteExecutionId}");
    var invitationParent=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={invitation.BudgetId}"))!;
    await ExpectFailure(()=>DocumentState("ejecucion",inviteExecutionId,invitation.BudgetId,"TERMINADA"),"Transición","Ejecución pendiente no salta directamente a terminada");
    await DocumentState("ejecucion",inviteExecutionId,invitation.BudgetId,"PROGRAMADA");
    await DocumentState("ejecucion",inviteExecutionId,invitation.BudgetId,"EN_EJECUCION");
    await DocumentState("ejecucion",inviteExecutionId,invitation.BudgetId,"TERMINADA","2026-11-04");
    await ExpectFailure(()=>DocumentState("oc-cliente",ocId,invitation.BudgetId,"CERRADA_OPERATIVAMENTE"),"guía registrada","Cierre OC requiere guía registrada");
    invitationParent=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={invitation.BudgetId}"))!;
    var inviteGuide=await documents.SaveAsync(guideKind,actor,invitation.BudgetId,invitationParent,JsonSerializer.Serialize(new{FechaActa="2026-11-04",NumeroActa="INV-0008C"}),Guid.NewGuid(),null,null,CancellationToken.None);
    await DocumentState("oc-cliente",ocId,invitation.BudgetId,"CERRADA_OPERATIVAMENTE");
    Check(Convert.ToString(await Scalar(connection,$"SELECT Estado FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={ocId}"))=="CERRADA_OPERATIVAMENTE","OC cierra después de ejecución terminada y guía registrada");
    var closedConfirmation=(await documents.GetAsync(GestionServicios.Application.Followup.DocumentKind.Resolve("confirmaciones"),actor,confirmationId,null,1,CancellationToken.None))!;
    await documents.SaveAsync(GestionServicios.Application.Followup.DocumentKind.Resolve("confirmaciones"),actor,ocId,Convert.FromBase64String(closedConfirmation.Data.GetProperty("VersionPadre").GetString()!),JsonSerializer.Serialize(new{FechaConfirmacion="2026-11-03",NumeroConfirmacion="ACEP-0002B",MotivoCambio="Corregir observación sin reabrir OC"}),Guid.NewGuid(),confirmationId,Convert.FromBase64String(closedConfirmation.Data.GetProperty("Documento").GetProperty("VersionFila").GetString()!),CancellationToken.None);
    Check(Convert.ToString(await Scalar(connection,$"SELECT Estado FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={ocId}"))=="CERRADA_OPERATIVAMENTE","Editar confirmación no degrada una OC cerrada operativamente");
    await DocumentState("oc-cliente",ocId,invitation.BudgetId,"TRABAJO_COMPLETADO");
    await ExpectFailure(()=>DocumentState("ejecucion",inviteExecutionId,invitation.BudgetId,"EN_EJECUCION"),"Reabre la OC","Trabajo no se reabre mientras OC figura trabajo completado");
    await DocumentState("oc-cliente",ocId,invitation.BudgetId,"REGISTRADA");
    await DocumentState("ejecucion",inviteExecutionId,invitation.BudgetId,"EN_EJECUCION");
    Check(await Scalar(connection,$"SELECT FechaTerminoReal FROM dbo.Ejecucion WHERE EjecucionId={inviteExecutionId}") is DBNull,"Reapertura de trabajo limpia término actual y conserva historial");
    await DocumentState("confirmaciones",confirmationId,ocId,"RETIRADA");
    ocVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={ocId}"))!;
    var executionForRepository=await documents.GetAsync(executionKind,actor,inviteExecutionId,null,1,CancellationToken.None);
    await documents.ChangeStateAsync(executionKind,actor,inviteExecutionId,invitation.BudgetId,Convert.FromBase64String(executionForRepository!.Data.GetProperty("VersionPadre").GetString()!),Convert.FromBase64String(executionForRepository.Data.GetProperty("Documento").GetProperty("VersionFila").GetString()!),Guid.NewGuid(),"TERMINADA",new DateOnly(2026,11,5),"Técnico responsable","Término real",CancellationToken.None);
    Check(await Scalar(connection,$"SELECT FechaTerminoReal FROM dbo.Ejecucion WHERE EjecucionId={inviteExecutionId}") is DateTime repositoryDate&&repositoryDate.Date==new DateTime(2026,11,5),"Repositorio de estados conserva fecha real sin desfase horario");
    var replacementConfirmation=await documents.SaveAsync(GestionServicios.Application.Followup.DocumentKind.Resolve("confirmaciones"),actor,ocId,ocVersion,JsonSerializer.Serialize(new{FechaConfirmacion="2026-11-04",NumeroConfirmacion="ACEP-REEMPLAZO"}),Guid.NewGuid(),null,null,CancellationToken.None);
    Check(replacementConfirmation.Id!=confirmationId&&Convert.ToInt64(await Scalar(connection,$"SELECT COUNT_BIG(1) FROM dbo.ConfirmacionFacturacion WHERE OrdenCompraId={ocId}"))==2&&Convert.ToInt64(await Scalar(connection,$"SELECT COUNT_BIG(1) FROM dbo.ConfirmacionFacturacion WHERE OrdenCompraId={ocId} AND Vigente=1"))==1,"Retiro de confirmación conserva historia y permite solo una nueva vigente");
    await ExpectDomainFailure(()=>documents.ChangeStateAsync(executionKind,"sql-test-budget-only",inviteExecutionId,invitation.BudgetId,new byte[8],new byte[8],Guid.NewGuid(),"CANCELADA",new DateOnly(2026,11,5),"Responsable","Prueba",CancellationToken.None),"permiso","Cambio de estado documental exige permiso de edición SQL");
    var guideInvitation=await Save(connection,Payload([Manual()],attention:"INVITACION"));
    guideInvitation=await State(connection,guideInvitation,"ENVIADO");
    var guideAcceptanceOperation=Guid.NewGuid();
    var guideAcceptancePayload=new {FechaActa="2026-11-06",NumeroActa="AUTO-INVITACION"};
    var autoGuideId=await SaveDocument(connection,"GUIA",guideInvitation.BudgetId,guideInvitation.HeaderVersion,guideAcceptancePayload,guideAcceptanceOperation);
    Check(autoGuideId>0&&Convert.ToInt32(await Scalar(connection,$"""
        SELECT COUNT(1)
        FROM dbo.PresupuestoRevision AS r
        CROSS APPLY dbo.fn_Presupuesto_Estado(r.PresupuestoId,r.Estado,r.FechaEnvio) AS flujo
        WHERE r.RevisionId={guideInvitation.RevisionId} AND r.FechaAprobacion IS NULL
            AND r.Estado=N'ENVIADO' AND flujo.Estado=N'ENVIADO';
        """))==1,"Registrar guía después del envío deja el presupuesto en Enviada");
    Check(await SaveDocument(connection,"GUIA",guideInvitation.BudgetId,guideInvitation.HeaderVersion,guideAcceptancePayload,guideAcceptanceOperation)==autoGuideId&&Convert.ToInt64(await Scalar(connection,$"SELECT COUNT_BIG(1) FROM dbo.EventoAuditoria WHERE Entidad=N'PresupuestoRevision' AND RegistroId=N'{guideInvitation.RevisionId}' AND EstadoNuevo=N'APROBADO'"))==0,"Guardar o reintentar la guía no audita una aceptación");
    var guideInvitationVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={guideInvitation.BudgetId}"))!;
    var guideInvitationOrder=new {RevisionId=guideInvitation.RevisionId,NumeroOCCliente="OC-PRUEBA-AUDITORIA",Posicion="010",FechaEmisionOC="2026-11-06",FechaRecepcionOC="2026-11-06",Observacion="Servicio de prueba"};
    await Execute(connection,"CREATE OR ALTER TRIGGER dbo.trg_TestAutoAcceptanceFailure ON dbo.EventoAuditoria AFTER INSERT AS BEGIN SET NOCOUNT ON; IF EXISTS(SELECT 1 FROM inserted AS e WHERE e.Entidad=N'PresupuestoRevision' AND e.EstadoNuevo=N'APROBADO') THROW 51999,N'Fallo aceptación automática.',1; END;");
    try
    {
        await ExpectFailure(()=>SaveDocument(connection,"OC",guideInvitation.BudgetId,guideInvitationVersion,guideInvitationOrder,Guid.NewGuid()),"Fallo aceptación automática","Error al auditar aceptación revierte todo el registro de OC");
        Check(Convert.ToString(await Scalar(connection,$"SELECT Estado FROM dbo.PresupuestoRevision WHERE RevisionId={guideInvitation.RevisionId}"))=="ENVIADO"&&Convert.ToInt64(await Scalar(connection,$"SELECT COUNT_BIG(1) FROM dbo.OrdenCompraCliente WHERE PresupuestoId={guideInvitation.BudgetId}"))==0,"Fallo no deja presupuesto aceptado ni OC parcial");
    }
    finally {await Execute(connection,"DROP TRIGGER dbo.trg_TestAutoAcceptanceFailure;");}
    var regularization=await Save(connection,Payload([Manual(25)]));
    regularization=await State(connection,regularization,"ENVIADO");
    var regularizationOc=await documents.SaveAsync(ocKind,actor,regularization.BudgetId,regularization.HeaderVersion,JsonSerializer.Serialize(new{RevisionId=regularization.RevisionId,NumeroOCCliente="EMERG-0009A",Posicion="010",FechaEmisionOC="2026-11-03",FechaRecepcionOC="2026-11-03",Observacion="Servicio de prueba"}),Guid.NewGuid(),null,null,CancellationToken.None);
    regularization=regularization with{HeaderVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={regularization.BudgetId}"))!,RevisionVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.PresupuestoRevision WHERE RevisionId={regularization.RevisionId}"))!};
    await ExpectFailure(()=>Save(connection,Payload([Manual(99)]),regularization),"no admite cambios","Emergencia con OC mantiene bloqueados contenido e importes");
    Check(Convert.ToString(await Scalar(connection,$"SELECT Estado FROM dbo.PresupuestoRevision WHERE RevisionId={regularization.RevisionId}"))=="APROBADO","OC de emergencia acepta automáticamente sin regularización manual");
    Check(Convert.ToDecimal(await Scalar(connection,$"SELECT Total FROM dbo.PresupuestoRevision WHERE RevisionId={regularization.RevisionId}"))==59m,"Emergencia se regulariza después de OC sin recalcular importes");
    await ExpectFailure(()=>State(connection,regularization,"CANCELADO"),"Solo puedes marcar","Presupuesto aceptado con OC no se puede declarar No Ganada");
    await ExpectFailure(()=>DocumentState("guias",guideId,emergency.BudgetId,"ACEPTADA"),"no utiliza estados","Guía rechaza cambios de estado en SQL");
    async Task EditGuideForTest(string observation)
    {
        var original=await documents.GetAsync(guideKind,actor,guideId,null,1,CancellationToken.None);
        await documents.SaveAsync(guideKind,actor,emergency.BudgetId,Convert.FromBase64String(original!.Data.GetProperty("VersionPadre").GetString()!),JsonSerializer.Serialize(new{FechaActa="2026-11-03",NumeroActa="GUIA-0007B",Observacion=observation,MotivoCambio="Corrección de datos de guía"}),Guid.NewGuid(),guideId,Convert.FromBase64String(original.Data.GetProperty("Documento").GetProperty("VersionFila").GetString()!),CancellationToken.None);
    }
    var priorGuideObservation=Convert.ToString(await Scalar(connection,$"SELECT Observacion FROM dbo.GuiaConformidad WHERE GuiaId={guideId}"));
    await Execute(connection,"""
        CREATE OR ALTER TRIGGER dbo.trg_TestAuditFailure ON dbo.EventoAuditoria AFTER INSERT AS
        BEGIN
            SET NOCOUNT ON;
            IF EXISTS(SELECT 1 FROM inserted AS evento WHERE evento.Entidad=N'GuiaConformidad' AND evento.Accion=N'ACTUALIZAR')
                THROW 51999,N'Fallo de auditoría provocado para prueba aislada.',1;
        END;
        """);
    try
    {
        await ExpectFailure(()=>EditGuideForTest("Prueba rollback"),"Fallo de auditoría","Fallo de auditoría revierte edición de guía");
        Check(Convert.ToString(await Scalar(connection,$"SELECT Observacion FROM dbo.GuiaConformidad WHERE GuiaId={guideId}"))==priorGuideObservation,"Fallo de edición conserva datos previos de guía");
    }
    finally{await Execute(connection,"DROP TRIGGER dbo.trg_TestAuditFailure;");}
    for(var eventIndex=0;eventIndex<25;eventIndex++)await EditGuideForTest("Cambio "+eventIndex);
    var fullHistory=await repository.GetAsync(actor,emergency.BudgetId,null,1,CancellationToken.None);
    var nextHistory=await repository.GetAsync(actor,emergency.BudgetId,null,2,CancellationToken.None)??throw new InvalidOperationException("Falta segunda página del expediente.");
    Check(fullHistory!.Audit.Count==20&&fullHistory.AuditTotal>20&&nextHistory!.Audit.Count>0&&!fullHistory.Audit.Select(row=>row.Id).Intersect(nextHistory.Audit.Select(row=>row.Id)).Any(),"Expediente consolida eventos repetidos con páginas SQL sin duplicación");
    var limitedHistory=await repository.GetAsync("sql-test-budget-only",emergency.BudgetId,null,1,CancellationToken.None);
    Check(limitedHistory!.Audit.All(row=>row.Entity is "Presupuesto" or "PresupuestoRevision")&&limitedHistory.AuditTotal<fullHistory.AuditTotal,"Historial del presupuesto no revela documentos sin permiso específico");
    var oldestHistory=await repository.GetAsync(actor,emergency.BudgetId,null,3,CancellationToken.None);
    Check(fullHistory.Audit.Concat(nextHistory.Audit).Concat(oldestHistory!.Audit).Any(row=>row.Entity=="ArchivoAdjunto")&&fullHistory.Audit.Concat(nextHistory.Audit).Concat(oldestHistory.Audit).Any(row=>row.Entity=="Ejecucion"),"Historial consolidado incluye archivos y ejecución del mismo expediente");
    var updatedBudgetPage=await repository.ListAsync(actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),emergency.Number,1,null,CancellationToken.None);
    var latestUpdated=updatedBudgetPage.Rows.Single(row=>row.BudgetId==emergency.BudgetId);
    Check(latestUpdated.UpdatedAt.HasValue&&latestUpdated.UpdatedAt.Value.UtcDateTime==(DateTime)(await Scalar(connection,$"SELECT FechaActualizacion FROM dbo.Presupuesto WHERE PresupuestoId={emergency.BudgetId}"))!,"Listado presupuesto muestra la última actualización documental");
    Check(latestUpdated.ExecutionCompleted && latestUpdated.ExecutionEndedOn.HasValue && (await repository.GetAsync(actor,emergency.BudgetId,null,1,default))!.Data.GetProperty("EjecucionTerminada").GetBoolean(),
        "La ejecución compartida se muestra como terminada en el listado y la ficha del presupuesto");
    Check(latestUpdated.ExecutionId==execution.Id&&latestUpdated.GuideId==guideId,"Listado SQL de presupuestos identifica ejecución y guía ya registradas");
    Check(await repository.GetAsync(actor,999999,null,1,CancellationToken.None) is null,"Consulta SQL de presupuesto inexistente devuelve vacío sin error");
    var noOrderInvitation=await Save(connection,Payload([Manual()],attention:"INVITACION"));
    var executionDetails=JsonSerializer.Serialize(new{Responsable="Técnico",FechaProgramada="2026-11-03"});
    Task<GestionServicios.Application.Followup.DocumentSaved> RegisterInvitationExecution()
        => documents.SaveAsync(executionKind,actor,noOrderInvitation.BudgetId,noOrderInvitation.HeaderVersion,executionDetails,Guid.NewGuid(),null,null,CancellationToken.None);
    await ExpectDomainFailure(RegisterInvitationExecution,"después de la aceptación","Ejecución bloqueada con presupuesto Registrado");
    noOrderInvitation=await State(connection,noOrderInvitation,"ENVIADO");
    await ExpectDomainFailure(RegisterInvitationExecution,"después de la aceptación","Ejecución bloqueada con presupuesto Enviada");
    await SaveDocument(connection,"GUIA",noOrderInvitation.BudgetId,noOrderInvitation.HeaderVersion,new{FechaActa="2026-11-03",NumeroActa="EJECUCION-INVITACION"},Guid.NewGuid());
    noOrderInvitation=noOrderInvitation with{HeaderVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={noOrderInvitation.BudgetId}"))!};
    await ExpectDomainFailure(RegisterInvitationExecution,"después de la aceptación","Ejecución bloqueada aunque haya guía si falta la OC");
    var immediateEmergency=await Save(connection,Payload([Manual()]));
    immediateEmergency=await State(connection,immediateEmergency,"ENVIADO");
    await SaveDocument(connection,"GUIA",immediateEmergency.BudgetId,immediateEmergency.HeaderVersion,new{FechaActa="2026-11-03",NumeroActa="EJECUCION-EMERGENCIA"},Guid.NewGuid());
    immediateEmergency=immediateEmergency with{HeaderVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={immediateEmergency.BudgetId}"))!};
    await SaveDocument(connection,"OC",immediateEmergency.BudgetId,immediateEmergency.HeaderVersion,
        new {RevisionId=immediateEmergency.RevisionId,NumeroOCCliente="OC-INICIO-EMERGENCIA",Posicion="010",FechaEmisionOC="2026-11-03",FechaRecepcionOC="2026-11-03",Observacion="Servicio de prueba"},Guid.NewGuid());
    immediateEmergency=immediateEmergency with{HeaderVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={immediateEmergency.BudgetId}"))!};
    var immediateExecution=await documents.SaveAsync(executionKind,actor,immediateEmergency.BudgetId,immediateEmergency.HeaderVersion,JsonSerializer.Serialize(new{Responsable="Técnico de emergencia"}),Guid.NewGuid(),null,null,CancellationToken.None);
    await DocumentState("ejecucion",immediateExecution.Id,immediateEmergency.BudgetId,"EN_EJECUCION");
    Check(Convert.ToString(await Scalar(connection,$"SELECT Estado FROM dbo.Ejecucion WHERE EjecucionId={immediateExecution.Id}"))=="EN_EJECUCION","Emergencia con OC puede iniciar directamente sin programación");
    await ExpectFailure(()=>DocumentState("oc-cliente",ocId,invitation.BudgetId,"CANCELADA"),"Retira la confirmación","Cancelación OC exige resolver confirmación y guía vigentes");
    await DocumentState("confirmaciones",replacementConfirmation.Id,ocId,"RETIRADA");
    await DocumentState("oc-cliente",ocId,invitation.BudgetId,"CANCELADA");
    await DocumentState("oc-cliente",ocId,invitation.BudgetId,"REGISTRADA");
    Check(Convert.ToInt64(await Scalar(connection,$"SELECT COUNT_BIG(1) FROM dbo.OrdenCompraCliente WHERE PresupuestoId={invitation.BudgetId}"))==1,"Cancelar y reactivar OC conserva el mismo registro único");
    var guideImageOperation=Guid.NewGuid();
    var currentGuide=(await documents.GetAsync(guideKind,actor,inviteGuide.Id,null,1,default))!;
    var guideImage=await documents.SaveAsync(guideKind,actor,invitation.BudgetId,currentGuide.Data.GetProperty("VersionPadre").GetBytesFromBase64(),
        JsonSerializer.Serialize(new{FechaActa="2026-11-04",NumeroActa="INV-0008C",MotivoCambio="Adjuntar foto de la guía",
            Adjunto=new{NombreOriginal="imagen.png",ClaveAlmacenamiento=$"Guia/INV-0008C/{guideImageOperation:N}.png",TipoContenido="image/png",TamanoBytes=20,SHA256=new string('B',64)}}),
        guideImageOperation,inviteGuide.Id,currentGuide.Data.GetProperty("Documento").GetProperty("VersionFila").GetBytesFromBase64(),default);
    Check(guideImage.FileId is long guideImageId && (await filesRepository.GetAsync(guideKind,actor,guideImageId,default))?.Metadata.TipoContenido=="image/png",
        "SQL vincula una foto PNG a la guía existente y la devuelve para consulta");
    async Task<long> MarkInvoice(long order,byte[] version,Guid operation,long? reference=null,byte[]? referenceVersion=null,bool withdraw=false)
    {
        await using var command=new SqlCommand("dbo.spu_Facturado_Guardar",connection){CommandType=CommandType.StoredProcedure};
        command.Parameters.AddWithValue("@UsuarioId",actor);command.Parameters.AddWithValue("@CorrelacionId",operation);command.Parameters.AddWithValue("@OrdenCompraId",order);
        command.Parameters.Add("@VersionOC",SqlDbType.Binary,8).Value=version;command.Parameters.Add("@FechaDocumento",SqlDbType.Date).Value=new DateTime(2026,11,3);
        command.Parameters.AddWithValue("@CodigoTipoDocumento","01");command.Parameters.AddWithValue("@Serie","F001");command.Parameters.AddWithValue("@NumeroDocumento","000012A");
        command.Parameters.Add("@ReferenciaId",SqlDbType.BigInt).Value=(object?)reference??DBNull.Value;command.Parameters.Add("@VersionReferencia",SqlDbType.Binary,8).Value=(object?)referenceVersion??DBNull.Value;
        command.Parameters.AddWithValue("@Retirar",withdraw);command.Parameters.AddWithValue("@Motivo","Prueba aislada de referencia externa");
        return Convert.ToInt64(await command.ExecuteScalarAsync());
    }
    var markOrder=regularizationOc.Id;
    async Task<string> OrderCommercialState(long id)
        => (await documents.GetAsync(ocKind,actor,id,null,1,default))!.Data.GetProperty("EstadoComercialOC").GetString()!;
    Check(await OrderCommercialState(markOrder)=="REGISTRADA","OC con ejecución abierta permanece Registrado");
    var markVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={markOrder}"))!;
    await ExpectFailure(()=>MarkInvoice(markOrder,markVersion,Guid.NewGuid()),"confirmación del cliente","Facturado exige confirmación del cliente de la OC");
    var completionParent=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={regularization.BudgetId}"))!;
    var completeWork=await documents.SaveAsync(executionKind,actor,regularization.BudgetId,completionParent,JsonSerializer.Serialize(new{Responsable="Técnico de cierre"}),Guid.NewGuid(),null,null,CancellationToken.None);
    await DocumentState("ejecucion",completeWork.Id,regularization.BudgetId,"EN_EJECUCION");
    await DocumentState("ejecucion",completeWork.Id,regularization.BudgetId,"TERMINADA");
    completionParent=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={regularization.BudgetId}"))!;
    var completeGuide=await documents.SaveAsync(guideKind,actor,regularization.BudgetId,completionParent,JsonSerializer.Serialize(new{FechaActa="2026-11-03",NumeroActa="FACT-GUIA-01"}),Guid.NewGuid(),null,null,CancellationToken.None);
    await documents.SaveAsync(GestionServicios.Application.Followup.DocumentKind.Resolve("confirmaciones"),actor,markOrder,markVersion,JsonSerializer.Serialize(new{FechaConfirmacion="2026-11-03",NumeroConfirmacion="CONF-FACT-01"}),Guid.NewGuid(),null,null,CancellationToken.None);
    markVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={markOrder}"))!;
    Check(await OrderCommercialState(markOrder)=="CONFIRMADO","Confirmación vigente establece Confirmado");
    var markOperation=Guid.NewGuid();var markId=await MarkInvoice(markOrder,markVersion,markOperation);
    Check(Convert.ToString(await Scalar(connection,$"SELECT CodigoTipoDocumento+N'|'+Serie+N'|'+NumeroDocumento FROM dbo.ReferenciaComprobanteExterno WHERE ReferenciaId={markId}"))=="01|F001|000012A","Facturado guarda código textual y número externo sin perder ceros");
    Check(await OrderCommercialState(markOrder)=="FACTURADO" &&
        (await repository.GetAsync(actor,regularization.BudgetId,null,1,default))!.Text("EstadoComercial")=="FACTURADA",
        "Marcado manual acredita Facturado en la OC y Facturada en el presupuesto");
    Check(await MarkInvoice(markOrder,markVersion,markOperation)==markId&&Convert.ToInt64(await Scalar(connection,$"SELECT COUNT_BIG(1) FROM dbo.ReferenciaComprobanteExterno WHERE OrdenCompraId={markOrder}"))==1,"Reintento Facturado no duplica referencia");
    markVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={markOrder}"))!;
    await ExpectFailure(()=>MarkInvoice(markOrder,markVersion,Guid.NewGuid()),"ya está marcada","OC no admite dos referencias vigentes");
    var markReferenceVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.ReferenciaComprobanteExterno WHERE ReferenciaId={markId}"))!;
    await MarkInvoice(markOrder,markVersion,Guid.NewGuid(),markId,markReferenceVersion,true);
    Check(Convert.ToInt64(await Scalar(connection,$"SELECT COUNT_BIG(1) FROM dbo.ReferenciaComprobanteExterno WHERE ReferenciaId={markId} AND Vigente=0 AND MotivoRetiro IS NOT NULL"))==1&&Convert.ToInt64(await Scalar(connection,$"SELECT COUNT_BIG(1) FROM dbo.EventoAuditoria WHERE Entidad=N'ReferenciaComprobanteExterno' AND RegistroId=N'{markId}'"))==2,"Retiro Facturado conserva referencia y auditoría con motivo");
    var invoiceRepository=new GestionServicios.Infrastructure.Billing.SqlInvoiceMarkRepository(new GestionServicios.Infrastructure.SqlConnectionFactory(localConnection+"Initial Catalog="+testDatabase+";"));
    var retiredReference=await invoiceRepository.GetAsync(actor,markOrder,1,CancellationToken.None);
    Check(retiredReference!.Value.GetProperty("Referencia").ValueKind==JsonValueKind.Null&&retiredReference.Value.GetProperty("Historial").GetArrayLength()==1,"Repositorio Facturado recupera historial retirado sin marcado vigente");
    var freshOrderVersion=Convert.FromBase64String(retiredReference.Value.GetProperty("VersionFila").GetString()!);
    var newMark=await invoiceRepository.SaveAsync(actor,new(markOrder,freshOrderVersion,Guid.NewGuid(),new DateOnly(2026,11,3),"03","B001","000001B",null,null,false,null),CancellationToken.None);
    var savedMark=await invoiceRepository.GetAsync(actor,markOrder,1,CancellationToken.None);
    Check(newMark>0&&savedMark!.Value.GetProperty("Referencia").GetProperty("CodigoTipoDocumento").GetString()=="03","Repositorio ADO.NET registra boleta con código textual 03");
    var savedReference=savedMark!.Value.GetProperty("Referencia");
    await invoiceRepository.SaveAsync(actor,new(markOrder,Convert.FromBase64String(savedMark.Value.GetProperty("VersionFila").GetString()!),Guid.NewGuid(),new DateOnly(2026,11,4),"03","B001","000002C",newMark,Convert.FromBase64String(savedReference.GetProperty("VersionFila").GetString()!),false,"Corrección de número externo"),CancellationToken.None);
    var correctedReference=await invoiceRepository.GetAsync(actor,markOrder,1,CancellationToken.None);
    Check(correctedReference!.Value.GetProperty("Auditoria").GetArrayLength()==4&&correctedReference.Value.GetProperty("Auditoria")[0].GetProperty("CambiosJson").GetString()!.Contains("000001B"),"Corrección Facturado conserva valor anterior en auditoría consultable");
    var invoicedList=await documents.ListAsync(ocKind,actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),"EMERG-0009A",1,null,null,CancellationToken.None);
    Check(invoicedList.Rows.Single().GetProperty("Facturado").GetProperty("NumeroDocumento").GetString()=="000002C","Listado OC muestra la referencia Facturado vigente tras corregir");
    await Execute(connection,"INSERT INTO dbo.RolPermiso(RoleId,CodigoPermiso) VALUES(N'sql-test-budget-role',N'OC_CLIENTE.CONSULTAR');");
    var restrictedInvoiceList=await documents.ListAsync(ocKind,"sql-test-budget-only",DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),"EMERG-0009A",1,null,null,CancellationToken.None);
    Check(restrictedInvoiceList.Rows.Single().GetProperty("Facturado").ValueKind==JsonValueKind.Null,"Consulta OC sin permiso Facturado no revela datos del comprobante");
    async Task<JsonElement> Dashboard(string user,DateTime from,DateTime until)
    {
        await using var command=new SqlCommand("dbo.spu_Dashboard_Obtener",connection){CommandType=CommandType.StoredProcedure};command.Parameters.AddWithValue("@UsuarioId",user);command.Parameters.Add("@Desde",SqlDbType.DateTime2).Value=from;command.Parameters.Add("@HastaExclusiva",SqlDbType.DateTime2).Value=until;
        return JsonSerializer.Deserialize<JsonElement>(Convert.ToString(await command.ExecuteScalarAsync())!);
    }
    async Task<(JsonElement[] Rows,long Total)> Report(string code,string user=actor)
    {
        await using var command=new SqlCommand("dbo.spu_Reporte_Listar",connection){CommandType=CommandType.StoredProcedure};command.Parameters.AddWithValue("@UsuarioId",user);command.Parameters.AddWithValue("@Reporte",code);command.Parameters.Add("@Desde",SqlDbType.DateTime2).Value=DateTime.UtcNow.AddDays(-1);command.Parameters.Add("@HastaExclusiva",SqlDbType.DateTime2).Value=DateTime.UtcNow.AddDays(1);
        await using var reader=await command.ExecuteReaderAsync();await reader.ReadAsync();var rows=JsonSerializer.Deserialize<JsonElement[]>(reader.GetString(0))!;await reader.NextResultAsync();await reader.ReadAsync();return(rows,reader.GetInt64(0));
    }
    var dashboard=await Dashboard(actor,DateTime.UtcNow.AddDays(-1),DateTime.UtcNow.AddDays(1));
    Check(dashboard.GetProperty("Presupuestos").GetInt64()==Convert.ToInt64(await Scalar(connection,"SELECT COUNT_BIG(1) FROM dbo.Presupuesto")),"Dashboard cuenta un presupuesto por expediente sin duplicar revisiones");
    Check(dashboard.GetProperty("Ordenes").GetInt64()==Convert.ToInt64(await Scalar(connection,"SELECT COUNT_BIG(1) FROM dbo.OrdenCompraCliente")),"Dashboard concilia OC sin multiplicar confirmaciones históricas");
    Check(dashboard.GetProperty("ImportesPresupuesto").EnumerateArray().Select(row=>row.GetProperty("CodigoMoneda").GetString()).Distinct().Count()==2,"Dashboard separa importes PEN y USD");
    foreach(var code in new[]{"GANADOS","OC_COMPLETADAS","OC_CON_ACTA","OC_PENDIENTES_FACTURA"})
    {
        var report=await Report(code);Check(report.Rows.Length<=20&&report.Rows.Select(row=>row.GetProperty("Id").GetInt64()).Distinct().Count()==report.Rows.Length,"Reporte paginado sin documentos duplicados: "+code);
    }
    var pendingInvoice=await Report("OC_PENDIENTES_FACTURA");
    Check(!pendingInvoice.Rows.Any(row=>row.GetProperty("Id").GetInt64()==markOrder),"Reporte pendientes excluye OC marcada con referencia vigente");
    await ExpectFailure(()=>Dashboard("sql-test-budget-only",DateTime.UtcNow.AddDays(-1),DateTime.UtcNow.AddDays(1)),"permiso","Indicadores exigen permiso de reportes");
    var curveBudget=await Save(connection,Payload([Manual()]));
    await Execute(connection,$"UPDATE dbo.Presupuesto SET FechaRegistro='2026-11-04T02:00:00' WHERE PresupuestoId={curveBudget.BudgetId};");
    var peruvianDashboard=await Dashboard(actor,new DateTime(2026,11,3,5,0,0),new DateTime(2026,11,4,5,0,0));
    Check(peruvianDashboard.GetProperty("Movimientos").EnumerateArray().Any(row=>row.GetProperty("Fecha").GetString()=="2026-11-03"),"Movimientos agrupan por fecha Perú aunque el registro UTC sea del día siguiente");
    var reportingRepository=new GestionServicios.Infrastructure.Reporting.SqlReportingRepository(new GestionServicios.Infrastructure.SqlConnectionFactory(localConnection+"Initial Catalog="+testDatabase+";"));
    var uploadedOn=new DateOnly(2026,12,10);
    var firstOrderVersion=new GestionServicios.Application.Followup.OrderVersion(ocId,
        (byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={ocId}"))!);
    await ExpectDomainFailure(() => documents.MarkUploadAsync(actor,uploadedOn,[firstOrderVersion,new(long.MaxValue,new byte[8])],default),
        "Una orden cambió","El lote de subida rechaza una selección desactualizada o inexistente");
    Check(await Scalar(connection,$"SELECT FechaSubidaPlataforma FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={ocId}") is DBNull,
        "El lote rechazado no modifica ninguna fecha");
    Check(await documents.MarkUploadAsync(actor,uploadedOn,[firstOrderVersion],default)==1 &&
        await documents.MarkUploadAsync(actor,uploadedOn,[firstOrderVersion],default)==0 &&
        Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.EventoAuditoria WHERE Entidad=N'OrdenCompraCliente' AND RegistroId=N'{ocId}' AND Accion=N'MARCAR_SUBIDA_PLATAFORMA'"))==1,
        "El marcado persiste y audita la fecha, y el reintento no duplica el evento");
    await ExpectDomainFailure(() => documents.MarkUploadAsync(actor,uploadedOn.AddDays(1),[firstOrderVersion],default),
        "Una orden cambió","Una versión anterior no reemplaza una fecha ya modificada");
    var tracking=await reportingRepository.ReportAsync(actor,"SEGUIMIENTO_OC",DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),1,default,filters:new(Export:true),clientId:1,storeId:1);
    var trackedOrder=tracking.Rows.Single(row=>row.GetProperty("Id").GetInt64()==ocId);
    Check(trackedOrder.GetProperty("FechaSubidaPlataforma").GetString()=="2026-12-10"
        && trackedOrder.GetProperty("CantidadOC").GetDecimal()==12.50m
        && trackedOrder.GetProperty("Total").GetDecimal()==Convert.ToDecimal(await Scalar(connection,$"SELECT Subtotal FROM dbo.PresupuestoRevision WHERE RevisionId={invitation.RevisionId}")),
        "El cuadro reúne la fecha, cantidad de OC y subtotal sin IGV de la revisión vinculada");
    var directoryFilters = new GestionServicios.Infrastructure.Maintenance.SqlCustomerStoreFilters(
        new GestionServicios.Infrastructure.SqlConnectionFactory(localConnection+"Initial Catalog="+testDatabase+";"));
    var selectedCustomer = await directoryFilters.ResolveAsync(actor, 1, 1, default);
    Check(selectedCustomer?.Store is { Id: 1, Fico: "F001" } && await directoryFilters.ResolveAsync(actor, 1, 2, default) is null,
        "El selector resuelve la tienda del cliente con su FICO y rechaza una tienda ajena");
    var customerOptions = await directoryFilters.ListAsync(actor, 1, "T1", 1, default);
    Check(customerOptions.Total==1 && customerOptions.Rows.Single() is { Id: 1, Fico: "F001" }, "El selector devuelve el FICO de las opciones de tienda");
    var filterFrom=DateTimeOffset.UtcNow.AddDays(-1);
    var filterUntil=DateTimeOffset.UtcNow.AddDays(1);
    var filterBudgets = new GestionServicios.Infrastructure.Budgets.SqlBudgetRepository(
        new GestionServicios.Infrastructure.SqlConnectionFactory(localConnection+"Initial Catalog="+testDatabase+";"));
    var exactBudgets=await filterBudgets.ListAsync(actor,filterFrom,filterUntil,null,1,null,default,clientId:1,storeId:1);
    var otherBudgets=await filterBudgets.ListAsync(actor,filterFrom,filterUntil,null,1,null,default,clientId:1,storeId:2);
    Check(exactBudgets.Total>0 && exactBudgets.Rows.All(row=>row.StoreFico=="F001") && otherBudgets.Total==0, "Presupuestos filtra por identificador y devuelve el FICO de la tienda");
    foreach (var kind in new[] { ocKind, guideKind })
    {
        var exact=await documents.ListAsync(kind,actor,filterFrom,filterUntil,null,1,null,null,default,clientId:1,storeId:1);
        var other=await documents.ListAsync(kind,actor,filterFrom,filterUntil,null,1,null,null,default,clientId:1,storeId:2);
        Check(exact.Total>0 && exact.Rows.All(row=>row.GetProperty("TiendaCentroSAPFICO").GetString()=="F001") && other.Total==0, "El filtro exacto y el FICO de tienda se aplican en SQL a "+kind.Code);
    }
    var exactReport=await reportingRepository.ReportAsync(actor,"PRESUPUESTO",filterFrom,filterUntil,1,default,filters:new(Export:true),clientId:1,storeId:1);
    var otherReport=await reportingRepository.ReportAsync(actor,"PRESUPUESTO",filterFrom,filterUntil,1,default,filters:new(Export:true),clientId:1,storeId:2);
    Check(exactReport.Total>0 && exactReport.Rows.Count==exactReport.Total && exactReport.Rows.All(row=>row.GetProperty("Fico").GetString()=="F001") && otherReport.Total==0 && otherReport.Amounts.Count==0,
        "La impresión completa de reportes devuelve el FICO y aplica el filtro a filas, conteo e importes");
    await Execute(connection,$"""
        UPDATE dbo.PresupuestoRevision SET FechaEmision='20261105',FechaEjecucion='20261130' WHERE RevisionId={curveBudget.RevisionId};
        INSERT INTO dbo.ContactoCliente (ClienteId,TiendaId,Nombre,Cargo,Activo,UsuarioRegistro)
        VALUES (1,1,N'Coordinador de envío',N'COORDINADOR',1,N'sql-test-editor'),
               (1,1,N'Encargado de envío',N'ENCARGADO',1,N'sql-test-editor'),
               (1,1,N'Contacto inactivo',N'COORDINADOR',0,N'sql-test-editor');
        """);
    var dispatchReport=await reportingRepository.ReportAsync(actor,"CUADRO_ENVIO",
        new DateTimeOffset(2026,11,5,5,0,0,TimeSpan.Zero),new DateTimeOffset(2026,11,6,5,0,0,TimeSpan.Zero),
        1,CancellationToken.None,filters:new(Search:curveBudget.Number));
    var budgetTracking=await reportingRepository.ReportAsync(actor,"SEGUIMIENTO_PRESUPUESTO",
        new DateTimeOffset(2026,11,5,5,0,0,TimeSpan.Zero),new DateTimeOffset(2026,11,6,5,0,0,TimeSpan.Zero),
        1,CancellationToken.None,filters:new(Search:curveBudget.Number,Export:true),clientId:1,storeId:1);
    var trackedBudget=budgetTracking.Rows.Single();
    Check(trackedBudget.GetProperty("Id").GetInt64()==curveBudget.BudgetId &&
        trackedBudget.GetProperty("FechaEmision").GetString()=="2026-11-05" &&
        trackedBudget.GetProperty("FechaEjecucion").GetString()=="2026-11-30" &&
        trackedBudget.GetProperty("Total").GetDecimal()==200m &&
        trackedBudget.GetProperty("Guia").ValueKind==JsonValueKind.Null &&
        trackedBudget.GetProperty("NumeroCliente").ValueKind==JsonValueKind.Null,
        "El cuadro de presupuestos filtra por emisión, usa el subtotal y conserva presupuestos sin guía ni OC");
    var dispatchRow=dispatchReport.Rows.Single();
    Check(dispatchRow.GetProperty("Id").GetInt64()==curveBudget.BudgetId &&
        dispatchRow.GetProperty("Coordinador").GetString()=="Coordinador de envío" &&
        dispatchRow.GetProperty("Encargado").GetString()=="Encargado de envío" &&
        dispatchRow.GetProperty("FechaEmision").GetString()=="2026-11-05" &&
        dispatchRow.GetProperty("FechaEjecucion").GetString()=="2026-11-30" &&
        dispatchRow.GetProperty("CentroPew").GetString()==dispatchRow.GetProperty("TiendaNombre").GetString() &&
        dispatchRow.GetProperty("Fico").GetString()=="F001" &&
        dispatchRow.GetProperty("Total").GetDecimal()==200m &&
        dispatchRow.GetProperty("Guia").ValueKind==JsonValueKind.Null,
        "Cuadro de envío filtra por emisión y consulta contactos por cargo, tienda, ejecución y subtotal neto");
    var pendingOrderReport=await reportingRepository.ReportAsync(actor,"PENDIENTES_OC",
        new DateTimeOffset(2026,11,30,5,0,0,TimeSpan.Zero),new DateTimeOffset(2026,12,1,5,0,0,TimeSpan.Zero),
        1,CancellationToken.None,filters:new(Search:curveBudget.Number));
    var pendingOrderRow=pendingOrderReport.Rows.Single();
    Check(pendingOrderRow.GetProperty("Id").GetInt64()==curveBudget.BudgetId &&
        pendingOrderRow.GetProperty("FechaEjecucion").GetString()=="2026-11-30" &&
        pendingOrderRow.GetProperty("Total").GetDecimal()==200m &&
        pendingOrderRow.GetProperty("OCInterno").ValueKind==JsonValueKind.Null,
        "Cuadro de pendientes de OC usa fecha de ejecución y subtotal y solo muestra presupuestos sin OC");
    var hesFrom=new DateTimeOffset(2026,11,3,5,0,0,TimeSpan.Zero);
    var hesUntil=new DateTimeOffset(2026,11,6,5,0,0,TimeSpan.Zero);
    var hesWithoutOrder=await reportingRepository.ReportAsync(actor,"PENDIENTES_HES",hesFrom,hesUntil,
        1,CancellationToken.None,filters:new(Search:curveBudget.Number));
    Check(hesWithoutOrder.Rows.Single().GetProperty("Realizado").ValueKind==JsonValueKind.Null,
        "Pendientes HES incluye un presupuesto sin OC y deja Realizado sin indicador");
    var hesAlreadyConfirmed=await reportingRepository.ReportAsync(actor,"PENDIENTES_HES",hesFrom,hesUntil,
        1,CancellationToken.None,filters:new(Search:regularization.Number));
    Check(hesAlreadyConfirmed.Total==0,"Pendientes HES excluye presupuestos con confirmación vigente");
    var reportFromRepository=await reportingRepository.ReportAsync(actor,"OC_PENDIENTES_FACTURA",DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),1,CancellationToken.None);
    Check(reportFromRepository.Rows.Count<=20&&reportFromRepository.Total>=reportFromRepository.Rows.Count&&reportFromRepository.Amounts.All(row=>row.Currency is "PEN" or "USD"),"Repositorio reportes recupera filas, conteo y totales por moneda reales");
    var realDashboard=await reportingRepository.DashboardAsync(actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),CancellationToken.None);
    Check(realDashboard.GetProperty("VerOC").GetBoolean()&&realDashboard.GetProperty("Ordenes").GetInt64()>0,"Repositorio de indicadores recupera las fuentes autorizadas");
    for(var reportIndex=0;reportIndex<25;reportIndex++)
    {
        var reportBudget=await Save(connection,Payload([Manual(1)]));
        reportBudget=await State(connection,reportBudget,"ENVIADO");
        await SaveDocument(connection,"OC",reportBudget.BudgetId,reportBudget.HeaderVersion,
            new {RevisionId=reportBudget.RevisionId,NumeroOCCliente="PRUEBA-REPORTE-"+reportIndex,Posicion="010",FechaEmisionOC="2026-11-05",FechaRecepcionOC="2026-11-05",Observacion="Servicio de prueba"},Guid.NewGuid());
    }
    var reportFirst=await reportingRepository.ReportAsync(actor,"GANADOS",DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),1,CancellationToken.None);
    var reportSecond=await reportingRepository.ReportAsync(actor,"GANADOS",DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),2,CancellationToken.None);
    Check(reportFirst.Rows.Count==20&&reportSecond.Rows.Count>0&&reportFirst.Total==reportSecond.Total&&!reportFirst.Rows.Select(row=>row.GetProperty("Id").GetInt64()).Intersect(reportSecond.Rows.Select(row=>row.GetProperty("Id").GetInt64())).Any(),"Reporte real pagina más de veinte documentos sin solapamiento");
    Check(reportFirst.Amounts.SequenceEqual(reportSecond.Amounts)&&reportFirst.Amounts.Sum(row=>row.Count)==reportFirst.Total,"Totales por moneda corresponden a toda la consulta y no cambian de página");
    var queueFirst=await reportingRepository.DashboardAsync(actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),CancellationToken.None);
    var queueSecond=await reportingRepository.DashboardAsync(actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),CancellationToken.None,queuePage:2);
    Check(queueFirst.GetProperty("VerPendientes").GetBoolean()&&queueFirst.GetProperty("Pendientes").GetArrayLength()==20&&queueSecond.GetProperty("Pendientes").GetArrayLength()>0&&!queueFirst.GetProperty("Pendientes").EnumerateArray().Select(row=>row.GetProperty("Id").GetInt64()).Intersect(queueSecond.GetProperty("Pendientes").EnumerateArray().Select(row=>row.GetProperty("Id").GetInt64())).Any(),"Bandeja histórica SQL pagina veinte expedientes sin repetirlos");
    Check(queueFirst.GetProperty("TotalPendientes").GetInt64()>queueFirst.GetProperty("PendientesPeriodo").GetInt64(),"Pendientes acumulados incluyen expedientes anteriores al período");
    var absentClient=await reportingRepository.DashboardAsync(actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),CancellationToken.None,client:"CLIENTE_NO_EXISTE_73");
    var absentStore=await reportingRepository.DashboardAsync(actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),CancellationToken.None,store:"TIENDA_NO_EXISTE_73");
    Check(absentClient.GetProperty("Presupuestos").GetInt64()==0&&absentClient.GetProperty("Ordenes").GetInt64()==0&&absentClient.GetProperty("Movimientos").GetArrayLength()==0&&absentClient.GetProperty("TotalPendientes").GetInt64()==0,"Filtro cliente se aplica a cifras, movimientos y pendientes");
    Check(absentStore.GetProperty("Presupuestos").GetInt64()==0&&absentStore.GetProperty("Ordenes").GetInt64()==0&&absentStore.GetProperty("Movimientos").GetArrayLength()==0&&absentStore.GetProperty("TotalPendientes").GetInt64()==0,"Filtro tienda se aplica a cifras, movimientos y pendientes");
    Check(queueFirst.GetProperty("Movimientos").EnumerateArray().Sum(row=>row.GetProperty("Presupuestos").GetInt64())==queueFirst.GetProperty("Presupuestos").GetInt64()&&queueFirst.GetProperty("Movimientos").EnumerateArray().Sum(row=>row.GetProperty("Ordenes").GetInt64())==queueFirst.GetProperty("Ordenes").GetInt64(),"Curvas actuales concilian registros de presupuestos y OC del período");
    Check(queueFirst.GetProperty("Movimientos").EnumerateArray().Sum(row=>row.GetProperty("Confirmaciones").GetInt64())==Convert.ToInt64(await Scalar(connection,"SELECT COUNT_BIG(1) FROM dbo.ConfirmacionFacturacion AS confirmacion INNER JOIN dbo.OrdenCompraCliente AS oc ON oc.OrdenCompraId=confirmacion.OrdenCompraId WHERE confirmacion.Vigente=1 AND oc.Estado<>N'CANCELADA'")),"Curva confirmación cuenta registros vigentes y no primeros eventos históricos");
    Check(queueFirst.GetProperty("Movimientos").EnumerateArray().Sum(row=>row.GetProperty("Marcados").GetInt64())==Convert.ToInt64(await Scalar(connection,"SELECT COUNT_BIG(1) FROM dbo.ReferenciaComprobanteExterno AS referencia INNER JOIN dbo.OrdenCompraCliente AS oc ON oc.OrdenCompraId=referencia.OrdenCompraId WHERE referencia.Vigente=1 AND oc.Estado<>N'CANCELADA'")),"Curva Facturado cuenta referencias vigentes, sin sumar retiradas");
    await Execute(connection,"INSERT INTO dbo.RolPermiso(RoleId,CodigoPermiso) VALUES(N'sql-test-budget-role',N'REPORTES.CONSULTAR');");
    var restrictedQueue=await reportingRepository.DashboardAsync("sql-test-budget-only",DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),CancellationToken.None);
    Check(!restrictedQueue.GetProperty("VerPendientes").GetBoolean()&&restrictedQueue.GetProperty("Pendientes").GetArrayLength()==0,"Bandeja no revela guía sin su permiso específico");
    var absentBudgetList=await repository.ListAsync(actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),null,1,null,CancellationToken.None,client:"CLIENTE_NO_EXISTE_73");
    var absentOrderList=await documents.ListAsync(ocKind,actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),null,1,null,null,CancellationToken.None,store:"TIENDA_NO_EXISTE_73");
    var absentReport=await reportingRepository.ReportAsync(actor,"GANADOS",DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),1,CancellationToken.None,client:"CLIENTE_NO_EXISTE_73");
    Check(absentBudgetList.Total==0&&absentOrderList.Total==0&&absentReport.Total==0&&absentReport.Amounts.Count==0,"Navegación a listados/reportes aplica filtros comerciales antes de conteo y totales");
    var approvedBudgetList=await repository.ListAsync(actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),null,1,"APROBADO",CancellationToken.None);
    Check(approvedBudgetList.Rows.Count>0&&approvedBudgetList.Rows.All(row=>row.State=="APROBADO"),"Acceso desde columnas del dashboard conserva estado en consulta SQL");
    var clientDashboard=await reportingRepository.DashboardAsync(actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),CancellationToken.None,client:listed.Rows[0].ClientName,store:listed.Rows[0].StoreName);
    Check(clientDashboard.GetProperty("Presupuestos").GetInt64()>0&&clientDashboard.GetProperty("Presupuestos").GetInt64()==queueFirst.GetProperty("Presupuestos").GetInt64(),"Cliente y tienda combinados recuperan los expedientes coincidentes del conjunto de prueba");
    foreach(var selection in new[]{(Code:"SIN_CONFIRMAR",Kind:"OC_PENDIENTES_FACTURA",Metric:"SinConfirmar"),(Code:"CONFIRMADAS",Kind:"OC_PENDIENTES_FACTURA",Metric:"ConfirmadasSinMarcar"),(Code:"LISTAS",Kind:"OC_PENDIENTES_FACTURA",Metric:"ListasParaMarcar"),(Code:"FACTURADAS",Kind:"OC_COMPLETADAS",Metric:"Facturadas")})
    {
        var selectedReport=await reportingRepository.ReportAsync(actor,selection.Kind,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),1,CancellationToken.None,situation:selection.Code);
        Check(selectedReport.Total==queueFirst.GetProperty(selection.Metric).GetInt64(),"Acceso rápido concilia exactamente su indicador: "+selection.Code);
    }
    await ExpectDomainFailure(()=>reportingRepository.ReportAsync(actor,"GANADOS",DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),1,CancellationToken.None,situation:"FACTURADAS"),"seguimiento","SQL rechaza aplicar seguimiento OC a presupuestos");

    var masters=new GestionServicios.Infrastructure.Maintenance.SqlMaintenanceRepository(new GestionServicios.Infrastructure.SqlConnectionFactory(localConnection+"Initial Catalog="+testDatabase+";"));
    var clientDefinition=GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find("clientes")!;
    async Task<long> MasterSave(string key,object payload,long? id=null,byte[]? version=null)=>await masters.SaveAsync(GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find(key)!,actor,id,version,JsonSerializer.Serialize(payload),CancellationToken.None);
    var autoClient=await MasterSave("clientes",new{Codigo="CLIENTE_ELEGIDO",TipoEntidad="JURIDICA",TipoIdentificacion="RUC",NumeroIdentificacion="20123456789",RazonSocial="Cliente automático",CodigoSAP="000SAP-A/01",Activo=true});
    var autoRecord=(await masters.GetAsync(clientDefinition,actor,autoClient))!;var generatedCode=autoRecord.Text("Codigo");
    Check(generatedCode=="CLI-000001","Clientes inicia su serie independiente en uno");
    Check(generatedCode.StartsWith("CLI-")&&generatedCode!="CLIENTE_ELEGIDO","Código de cliente generado en SQL ignora el enviado por el navegador");
    await MasterSave("clientes",new{Codigo="CODIGO_CAMBIADO",TipoEntidad="JURIDICA",TipoIdentificacion="RUC",NumeroIdentificacion="20123456789",RazonSocial="Cliente actualizado",CodigoSAP="000SAP-B/02",Activo=true},autoClient,Convert.FromBase64String(autoRecord.Text("VersionFila")));
    Check((await masters.GetAsync(clientDefinition,actor,autoClient))!.Text("Codigo")==generatedCode,"Código interno existente se conserva aunque el JSON intente cambiarlo");
    var sapClient=(await masters.GetAsync(clientDefinition,actor,autoClient))!;
    Check(autoRecord.Text("CodigoSAP")=="000SAP-A/01"&&sapClient.Text("CodigoSAP")=="000SAP-B/02","Código SAP alfanumérico por cliente conserva ceros y se actualiza con auditoría");
    var sapBudgets=new GestionServicios.Infrastructure.Budgets.SqlBudgetRepository(new GestionServicios.Infrastructure.SqlConnectionFactory(localConnection+"Initial Catalog="+testDatabase+";"));
    var sapDefaults=await sapBudgets.DefaultsAsync(actor,new DateOnly(2026,11,5),autoClient,null,CancellationToken.None);
    Check(sapDefaults.GetProperty("Proveedor").GetProperty("CodigoSAPProveedor").GetString()=="000SAP-B/02","Nuevo presupuesto toma SAP del cliente aunque no existan datos HYT por cliente");
    var naturalId=await MasterSave("clientes",new{TipoEntidad="NATURAL",TipoIdentificacion="DNI",NumeroIdentificacion="12345678",Nombres="Ana",Apellidos="Pérez",RazonSocial="Descartar",Activo=true});
    var storeWithClient=await MasterSave("tiendas",new{ClienteId=autoClient,Nombre="Tienda de listado",Activo=true});
    Check(Convert.ToString(await Scalar(connection,$"SELECT Codigo FROM dbo.Tienda WHERE TiendaId={storeWithClient}"))=="TIE-000001",
        "Tiendas inicia en uno aunque ya se hayan consumido códigos de cliente");
    await ExpectDomainFailure(()=>MasterSave("contactos",new{ClienteId=autoClient,Nombre="Contacto sin tienda",Activo=true}),
        "Selecciona una tienda", "El contacto exige una tienda al guardar");
    var contactWithClient=await MasterSave("contactos",new{ClienteId=autoClient,TiendaId=storeWithClient,Nombre="Contacto de listado",Activo=true});
    var contactsByStore = await masters.ListAsync(GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find("contactos")!,actor,"Tienda de listado",1);
    Check(contactsByStore.Rows.Any(row=>row.Id==contactWithClient&&row.StoreName=="Tienda de listado"),
        "El listado de contactos muestra y busca por tienda");
    foreach(var relatedKey in new[]{"tiendas","contactos"})
    {
        var relatedList=await masters.ListAsync(GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find(relatedKey)!,actor,generatedCode,1);
        Check(relatedList.Rows.Any(row=>row.ClientCode==generatedCode&&row.ClientName=="Cliente actualizado")&&relatedList.Total==1,"Listado y búsqueda por código de cliente en "+relatedKey);
    }
    var naturalStore=await MasterSave("tiendas",new{ClienteId=naturalId,Nombre="Tienda del cliente natural",Activo=true});
    var naturalContact=await MasterSave("contactos",new{ClienteId=naturalId,TiendaId=naturalStore,Nombre="Contacto natural",Activo=true});
    await ExpectDomainFailure(()=>MasterSave("contactos",new{ClienteId=naturalId,TiendaId=naturalStore,Nombre="Cargo inválido",Cargo="SUPERVISOR",Activo=true}),
        "cargo","SQL limita los cargos de contacto a Coordinador y Encargado");
    await Execute(connection,$"UPDATE dbo.ContactoCliente SET Cargo=N'Supervisor histórico' WHERE ContactoId={naturalContact};");
    var contactVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.ContactoCliente WHERE ContactoId={naturalContact}"))!;
    await MasterSave("contactos",new{ClienteId=naturalId,TiendaId=naturalStore,Nombre="Contacto natural",Activo=true},
        naturalContact,contactVersion);
    Check(Convert.ToString(await Scalar(connection,$"SELECT Cargo FROM dbo.ContactoCliente WHERE ContactoId={naturalContact}"))=="Supervisor histórico",
        "Editar otro dato conserva un cargo histórico sin opción en el selector");
    var naturalContacts=await masters.ListAsync(GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find("contactos")!,actor,"Ana Pérez",1);
    Check(naturalContacts.Rows.Any(row=>row.Id==naturalContact&&row.ClientName=="Ana Pérez"),"Contacto muestra y busca nombres/apellidos del cliente natural");
    var naturalSnapshot=(await masters.GetAsync(GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find("clientes")!,actor,naturalId))!;
    Check(naturalSnapshot.Text("RazonSocial")==""&&naturalSnapshot.Text("TipoIdentificacion")=="","Natural guarda número y nombres sin exigir tipo de documento");
    Check(await MasterSave("clientes",new{TipoEntidad="NATURAL",NumeroIdentificacion="12345678",Nombres="Ana",Apellidos="Pérez",Activo=true})>0,"SQL admite natural sin tipo de documento");
    Check(await MasterSave("clientes",new{TipoEntidad="JURIDICA",NumeroIdentificacion="20123456789",RazonSocial="Empresa",Activo=true})>0,"SQL admite jurídica sin tipo de documento");
    await ExpectDomainFailure(()=>MasterSave("clientes",new{TipoEntidad="JURIDICA",TipoIdentificacion="RUC",RazonSocial="Sin número",Activo=true}),"NumeroIdentificacion","SQL exige número de documento");
    async Task SaveLinks(object[] links)
    {
        var currentClient=(await masters.GetAsync(clientDefinition,actor,autoClient))!;
        await MasterSave("clientes",new{TipoEntidad="JURIDICA",NumeroIdentificacion="20123456789",RazonSocial="Cliente actualizado",CodigoSAP="000SAP-B/02",Activo=true,Enlaces=links},autoClient,Convert.FromBase64String(currentClient.Text("VersionFila")));
    }
    await SaveLinks([new{Id=(long?)null,Descripcion="Portal documentos",Url="https://example.com/documentos"},new{Id=(long?)null,Descripcion="Facturas",Url="https://example.com/facturas"}]);
    var linkedClient=(await masters.GetAsync(clientDefinition,actor,autoClient))!;
    var linkedRows=linkedClient.Values["Enlaces"];
    Check(linkedRows.GetArrayLength()==2&&linkedRows[0].GetProperty("Descripcion").GetString()=="Portal documentos","Cliente guarda varios enlaces ordenados con descripción");
    var firstLink=linkedRows[0].GetProperty("Id").GetInt64();
    await SaveLinks([new{Id=(long?)firstLink,Descripcion="Portal actualizado",Url="https://example.com/nuevo"}]);
    var changedLinks=(await masters.GetAsync(clientDefinition,actor,autoClient))!;
    Check(changedLinks.Values["Enlaces"].GetArrayLength()==1&&changedLinks.Values["Enlaces"][0].GetProperty("Id").GetInt64()==firstLink&&changedLinks.Audit.Any(entry=>{if(entry.Changes is null)return false;using var changes=JsonDocument.Parse(entry.Changes);var previous=changes.RootElement.GetProperty("Anterior");var current=changes.RootElement.GetProperty("Nuevo");return previous.ValueKind==JsonValueKind.Object&&previous.GetProperty("Enlaces")[0].GetProperty("Url").GetString()=="https://example.com/documentos"&&current.GetProperty("Enlaces")[0].GetProperty("Url").GetString()=="https://example.com/nuevo";}),"Editar y retirar enlaces conserva ID y auditoría anterior/nueva");
    await ExpectDomainFailure(()=>SaveLinks([new{Id=(long?)null,Descripcion="Inválido",Url="javascript:alert(1)"}]),"HTTP","SQL rechaza esquema no permitido sin perder enlaces anteriores");
    var otherClient=(await masters.GetAsync(clientDefinition,actor,naturalId))!;
    await ExpectDomainFailure(()=>MasterSave("clientes",new{TipoEntidad="NATURAL",Nombres="Ana",Apellidos="Pérez",NumeroIdentificacion="12345678",Activo=true,Enlaces=new[]{new{Id=firstLink,Descripcion="Ajeno",Url="https://example.com/ajeno"}}},naturalId,Convert.FromBase64String(otherClient.Text("VersionFila"))),"no pertenece","SQL rechaza un enlace de otro cliente");
    await SaveLinks([]);
    Check((await masters.GetAsync(clientDefinition,actor,autoClient))!.Values["Enlaces"].GetArrayLength()==0,"Cliente puede retirar todos los enlaces con auditoría");
    await Execute(connection,"UPDATE dbo.Cliente SET UrlCargaDocumentos=N'https://example.com/anterior' WHERE ClienteId=1; EXEC sys.sp_dropextendedproperty @name=N'HYT_EnlaceAnteriorMigrado',@level0type=N'SCHEMA',@level0name=N'dbo',@level1type=N'TABLE',@level1name=N'ClienteEnlaceDocumento';");
    async Task MigrateLinks()
    {
        var migration=(await File.ReadAllTextAsync(Path.Combine(sources,"Script/022_EnlacesDocumentosCliente.sql"))).Replace("SistemaWebHYT",testDatabase,StringComparison.Ordinal);
        foreach(var batch in Regex.Split(migration,@"^[ \t]*GO[ \t]*(?:--[^\r\n]*)?\r?$",RegexOptions.Multiline|RegexOptions.IgnoreCase))if(!string.IsNullOrWhiteSpace(batch))await Execute(connection,batch);
    }
    await MigrateLinks();await MigrateLinks();
    Check(Convert.ToInt64(await Scalar(connection,"SELECT COUNT_BIG(1) FROM dbo.ClienteEnlaceDocumento WHERE ClienteId=1 AND Url=N'https://example.com/anterior'"))==1,"Migración conserva el enlace anterior sin duplicarlo al repetir");
    await Execute(connection,"DELETE FROM dbo.ClienteEnlaceDocumento WHERE ClienteId=1;");await MigrateLinks();
    Check(Convert.ToInt64(await Scalar(connection,"SELECT COUNT_BIG(1) FROM dbo.ClienteEnlaceDocumento WHERE ClienteId=1"))==0,"Repetir migración no restaura enlaces retirados por el usuario");
    var parallel=await Task.WhenAll(Enumerable.Range(0,8).Select(index=>MasterSave("clientes",new{TipoEntidad="JURIDICA",TipoIdentificacion="RUC",NumeroIdentificacion="20123456789",RazonSocial="Alta paralela "+index,Activo=true})));
    Check(Convert.ToInt64(await Scalar(connection,"SELECT COUNT(DISTINCT Codigo) FROM dbo.Cliente WHERE ClienteId IN("+string.Join(',',parallel)+")"))==8,"Altas concurrentes reciben códigos distintos sin código manual");
    var unit=await MasterSave("unidades",new{Codigo="PKG",Descripcion="Paquete",Activo=true});
    Check((await masters.GetAsync(GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find("unidades")!,actor,unit))!.Text("Codigo")=="PKG","Abreviatura de unidad es libre y su identificador interno es automático");
    await ExpectDomainFailure(()=>MasterSave("unidades",new{Codigo="PKG",Descripcion="Otra",Activo=true}),"abreviatura","Unidad duplicada devuelve validación de abreviatura");
    var specialization=await MasterSave("especialidades",new{Codigo="MANUAL",Descripcion="Especialidad nueva",Activo=true});
    var serviceType=await MasterSave("tipos-servicio",new{Codigo="MANUAL",Descripcion="Tipo nuevo",Activo=true});
    await Execute(connection,"INSERT INTO dbo.Zona (Codigo,Descripcion,UsuarioRegistro) VALUES (N'ZON-000001',N'Zona histórica',N'sql-test-editor');");
    var zone=await MasterSave("zonas",new{Codigo="MANUAL",Descripcion="Zona nueva",Activo=true});
    Check((await masters.GetAsync(GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find("especialidades")!,actor,specialization))!.Text("Codigo")=="ESP-000001"&&(await masters.GetAsync(GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find("tipos-servicio")!,actor,serviceType))!.Text("Codigo")=="TS-000001"&&(await masters.GetAsync(GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find("zonas")!,actor,zone))!.Text("Codigo")=="ZON-000002","Especialidades, tipos y zonas usan series propias y omiten códigos ya ocupados");
    await ExpectDomainFailure(() => MasterSave("materiales", new { Posicion = 1148.5m, Descripcion = "Posicion decimal", UnidadMedidaId = unit, Activo = true }),
        "entero", "SQL rechaza una posicion de material con decimales");
    var material=await MasterSave("materiales",new{CodigoInterno="MANUAL",Posicion=1148,CodigoMaterialSAP="000SAP-A",CodigoDetraccion="022",Descripcion="Material con precios",UnidadMedidaId=unit,EspecialidadId=specialization,Activo=true,ZonaIds=new[]{zone}});
    var materialRecord=(await masters.GetAsync(GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find("materiales")!,actor,material))!;
    Check(materialRecord.Text("CodigoInterno").StartsWith("MAT-")&&materialRecord.Text("CodigoMaterialSAP")=="000SAP-A"&&materialRecord.Text("Posicion")=="1148","Material conserva SAP y posicion, y genera codigo interno");
    var tariff=await MasterSave("tarifarios",new{Codigo="MANUAL",Nombre="Tarifario del material",Activo=true});
    var tariffVersion=await MasterSave("versiones-tarifario",new{TarifarioId=tariff,CodigoMonedaPredeterminada="PEN",CodigoTipoIGVPredeterminado="SIN_IGV",ZonaIds=new[]{zone}});
    Check(materialRecord.Text("CodigoDetraccion")=="022" &&
        (await masters.CatalogsAsync(actor))["Withholding"].Any(option=>option.Code=="022"),
        "El maestro de materiales conserva el código de detracción del catálogo");
    var materialEntity=GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find("materiales")!;
    var withDetraction=await masters.ListAsync(materialEntity,actor,"Material con precios",1,active:true,affectedByWithholding:true);
    var withoutDetraction=await masters.ListAsync(materialEntity,actor,"Material con precios",1,active:true,affectedByWithholding:false);
    var inactiveMaterials=await masters.ListAsync(materialEntity,actor,"Material con precios",1,active:false,affectedByWithholding:true);
    Check(withDetraction.Total==1&&withDetraction.Rows.Single().Id==material&&withDetraction.Rows[0].AffectedByWithholding==true&&
        withoutDetraction.Total==0&&inactiveMaterials.Total==0,
        "Materiales filtra estado y afectación antes del conteo y paginación SQL");
    Check((await masters.CatalogsAsync(actor))["Withholding"].Single(option=>option.Code=="022").Percentage>0,
        "El catálogo compartido incluye el porcentaje de detracción");
    var price=await MasterSave("partidas-tarifario",new{VersionId=tariffVersion,MaterialId=material,Posicion="01-A",CodigoMaterialSAP="000SAP-A",TipoServicioId=serviceType,CodigoMoneda="PEN",CodigoTipoIGV="SIN_IGV",PrecioPEN=12.34m,PrecioUSD=(decimal?)null,Activo=true,ZonaIds=new[]{zone}});
    var prices=await masters.MaterialTariffsAsync(actor,material,1);
    Check(prices.Total==1&&prices.Rows.Single().GetProperty("Id").GetInt64()==price&&prices.Rows[0].GetProperty("PrecioPEN").GetDecimal()==12.34m&&prices.Rows[0].GetProperty("PrecioUSD").ValueKind==JsonValueKind.Null,"Precios de ficha recuperan moneda, zonas y USD vacío desde SQL");
    for(var priceIndex=0;priceIndex<22;priceIndex++)await MasterSave("partidas-tarifario",new{VersionId=tariffVersion,MaterialId=material,Posicion="P-"+priceIndex,CodigoMoneda="PEN",CodigoTipoIGV="SIN_IGV",PrecioPEN=10m,Activo=true,ZonaIds=Array.Empty<int>()});
    prices=await masters.MaterialTariffsAsync(actor,material,1);var nextPrices=await masters.MaterialTariffsAsync(actor,material,2);
    Check(prices.Total==1&&prices.Rows.Count==1&&nextPrices.Rows.Count==0,"El listado muestra una sola tarifa por material aunque existan partidas históricas");
    await ExpectDomainFailure(()=>masters.MaterialTariffsAsync("sql-test-budget-only",material,1),"permiso","Precios del material exigen consulta de materiales y tarifarios");
    var versionRecord=(await masters.GetAsync(GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find("versiones-tarifario")!,actor,tariffVersion))!;
    await masters.PublishVersionAsync(actor,tariffVersion,Convert.FromBase64String(versionRecord.Text("VersionFila")),CancellationToken.None);
    var priceRecord=(await masters.GetAsync(GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find("partidas-tarifario")!,actor,price))!;
    await ExpectDomainFailure(()=>MasterSave("partidas-tarifario",new{VersionId=tariffVersion,MaterialId=material,CodigoMoneda="PEN",CodigoTipoIGV="SIN_IGV",PrecioPEN=99m,Activo=true,ZonaIds=Array.Empty<int>()},price,Convert.FromBase64String(priceRecord.Text("VersionFila"))),"borrador","Precio publicado no se modifica desde ninguna ruta");
    var publishedVersion=(await masters.GetAsync(GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find("versiones-tarifario")!,actor,tariffVersion))!;
    var copiedVersion=await masters.CloneVersionAsync(actor,tariffVersion,Convert.FromBase64String(publishedVersion.Text("VersionFila")),CancellationToken.None);
    Check(copiedVersion!=tariffVersion&&Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.TarifarioPartida WHERE VersionId={copiedVersion} AND MaterialId={material}"))>0,"Copiar versión conserva las partidas históricas fuera del tarifario operativo");
    var ubigeoCatalogs=await masters.CatalogsAsync(actor);
    Check(ubigeoCatalogs["Departments"].Count==25&&ubigeoCatalogs["Provinces"].Count==196&&ubigeoCatalogs["Districts"].Count==1889,"Ubigeos copiados íntegros de FralseCont en HYT");
    await Execute(connection,"UPDATE dbo.Cliente SET DireccionFiscal=N'Av. Cliente 123',CodigoUbigeo='150101' WHERE ClienteId=1; UPDATE dbo.Tienda SET Direccion=N'Av. Tienda 456',CodigoUbigeo='150132' WHERE TiendaId=1; UPDATE dbo.ConfiguracionHYT SET ConsideracionesPresupuesto=N'Condiciones de prueba configuradas' WHERE Id=1;");
    var addressDefaults=await sapBudgets.DefaultsAsync(actor,new DateOnly(2026,11,5),1,1,CancellationToken.None);
    Check(addressDefaults.GetProperty("Cliente").GetProperty("DireccionFiscal").GetString()!.Contains("Av. Cliente 123 / LIMA / LIMA / LIMA")&&addressDefaults.GetProperty("Tienda").GetProperty("Direccion").GetString()!.Contains("SAN JUAN DE LURIGANCHO"),"Presupuesto recibe direcciones completas del cliente y tienda con ubigeo");
    Check(addressDefaults.GetProperty("Empresa").GetProperty("ConsideracionesPresupuesto").GetString()=="Condiciones de prueba configuradas","Datos iniciales incluyen las consideraciones de configuración HYT");
    var addressList=await masters.ListAsync(clientDefinition,actor,"CLI1",1,cancellationToken:CancellationToken.None);
    Check(addressList.Rows.Any(row=>row.Extra!.Contains("Av. Cliente 123 / LIMA / LIMA / LIMA")),"Listado de clientes muestra dirección con departamento provincia distrito");
    var addressedBudget=await Save(connection,Payload([]));
    Check(Convert.ToString(await Scalar(connection,$"SELECT ClienteDireccion+N' | '+TiendaDireccion FROM dbo.PresupuestoRevision WHERE RevisionId={addressedBudget.RevisionId}"))!.Contains("SAN JUAN DE LURIGANCHO"),"Presupuesto conserva dirección y ubigeo en su instantánea histórica");
    await Execute(connection,"UPDATE dbo.Cliente SET DireccionFiscal=N'Av. Cliente 789',CodigoUbigeo='150117' WHERE ClienteId=1;");
    var savedAddressBudget=await Save(connection,Payload([]),addressedBudget);
    Check(savedAddressBudget.RevisionId==addressedBudget.RevisionId &&
        Convert.ToString(await Scalar(connection,$"SELECT ClienteDireccion FROM dbo.PresupuestoRevision WHERE RevisionId={savedAddressBudget.RevisionId}"))
            =="Av. Cliente 789 / LIMA / LIMA / LOS OLIVOS",
        "Guardar con el mismo cliente y tienda actualiza la dirección y el distrito de la revisión");
    await ExpectDomainFailure(()=>MasterSave("tiendas",new{ClienteId=1,Nombre="Ubigeo inválido",CodigoUbigeo="999999",Activo=true}),"ubigeo","SQL rechaza distrito inexistente con mensaje de validación");
    var notesCompany=await companyRepository.GetAsync(actor,1,CancellationToken.None);
    var longNotes=new string('x',5000)+"\nCondiciones de presupuesto";
    await companyRepository.SaveAsync(actor,JsonSerializer.Serialize(new{Ruc=notesCompany!.Text("Ruc"),RazonSocial=notesCompany.Text("RazonSocial"),ConsideracionesPresupuesto=longNotes}),Convert.FromBase64String(notesCompany.Text("VersionFila")),CancellationToken.None);
    Check((await companyRepository.GetAsync(actor,1,CancellationToken.None))!.Text("ConsideracionesPresupuesto")==longNotes,"Configuración guarda consideraciones de más de 4000 caracteres sin truncarlas");
    var notesDefaults=await sapBudgets.DefaultsAsync(actor,new DateOnly(2026,11,5),1,1,CancellationToken.None);
    Check(notesDefaults.GetProperty("Empresa").GetProperty("ConsideracionesPresupuesto").GetString()==longNotes,"Nuevo presupuesto recibe las consideraciones completas de configuración");
    var beforeCompanyUbigeo=await companyRepository.GetAsync(actor,1,CancellationToken.None);
    await companyRepository.SaveAsync(actor,JsonSerializer.Serialize(new{Ruc=beforeCompanyUbigeo!.Text("Ruc"),RazonSocial=beforeCompanyUbigeo.Text("RazonSocial"),Direccion="Dirección HYT",CodigoUbigeo="150101",ConsideracionesPresupuesto=longNotes}),Convert.FromBase64String(beforeCompanyUbigeo.Text("VersionFila")),CancellationToken.None);
    var storedCompanyUbigeo=await companyRepository.GetAsync(actor,1,CancellationToken.None);
    Check(storedCompanyUbigeo!.Text("CodigoUbigeo")=="150101"&&storedCompanyUbigeo.Audit.Any(item=>item.Changes?.Contains("150101")==true),"Configuración HYT conserva y audita el ubigeo de su dirección");
    await ExpectDomainFailure(()=>companyRepository.SaveAsync(actor,JsonSerializer.Serialize(new{Ruc=storedCompanyUbigeo.Text("Ruc"),RazonSocial=storedCompanyUbigeo.Text("RazonSocial"),CodigoUbigeo="999999"}),Convert.FromBase64String(storedCompanyUbigeo.Text("VersionFila")),CancellationToken.None),"ubigeo","Configuración HYT rechaza un distrito inexistente");
    var companyMigration=(await File.ReadAllTextAsync(Path.Combine(sources,"Script/028_UbigeoConfiguracionHYT.sql"))).Replace("SistemaWebHYT",testDatabase,StringComparison.Ordinal);
    foreach(var batch in Regex.Split(companyMigration,@"^[ \t]*GO[ \t]*(?:--[^\r\n]*)?\r?$",RegexOptions.Multiline|RegexOptions.IgnoreCase))if(!string.IsNullOrWhiteSpace(batch))await Execute(connection,batch);
    Check((await companyRepository.GetAsync(actor,1,CancellationToken.None))!.Text("CodigoUbigeo")=="150101","Migración de ubigeo HYT repetible conserva la selección");
    var directPrice=await masters.SaveMaterialTariffAsync(actor,material,null,null,"CON_IGV",123.45m,null,true);
    var directRecord=(await masters.GetAsync(GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find("partidas-tarifario")!,actor,directPrice))!;
    Check(directRecord.Text("EsTarifarioMaterial").Equals("true",StringComparison.OrdinalIgnoreCase)&&directRecord.Text("VersionEstado")=="VIGENTE"&&directRecord.Text("PrecioUSD")=="","Tarifario directo queda disponible sin publicación manual y permite USD vacío");
    var filteredChoice=await sapBudgets.TariffsAsync(actor,1,new DateOnly(2026,11,5),"PEN",null,1,CancellationToken.None,material,directPrice);
    Check(filteredChoice.Rows.Count==1&&filteredChoice.Rows[0].TariffLineId==directPrice,"Ayuda de tarifa filtra el material y registro elegido en SQL");
    var defaultChoice=await sapBudgets.TariffsAsync(actor,0,new DateOnly(2026,11,5),"PEN",null,1,CancellationToken.None,material);
    Check(defaultChoice.Total==1&&defaultChoice.Rows.Single().TariffLineId==directPrice,"Seleccionar material precarga su único tarifario directo");
    var genericChoice=await sapBudgets.TariffsAsync(actor,0,new DateOnly(2026,11,5),"PEN",null,1,CancellationToken.None,material,directPrice);
    Check(genericChoice.Rows.Count==1,"Tarifa genérica del material disponible antes de seleccionar cliente");
    var privateChoice=await sapBudgets.TariffsAsync(actor,0,new DateOnly(2026,11,5),"PEN",null,1,CancellationToken.None,1,2);
    Check(privateChoice.Total==0,"Consulta sin cliente no ofrece tarifas privadas de otro cliente");
    var wrongChoice=await sapBudgets.TariffsAsync(actor,1,new DateOnly(2026,11,5),"PEN",null,1,CancellationToken.None,material+999,directPrice);
    Check(wrongChoice.Total==0,"Ayuda no devuelve tarifas de otro material");
    object NetDetail(long selectedMaterial,string tax="SIN_IGV")=>new{ClienteId=1,TiendaId=1,TipoAtencion="INVITACION",Descripcion="Detalle neto editable",DetalleNeto=true,Revision=new{TipoFormato="NUEVO",FechaEmision="2026-11-05",CodigoMoneda="PEN",CodigoTipoIGV=tax},Partidas=new[]{new{MaterialId=selectedMaterial,PartidaTarifarioId=directPrice,OrigenPrecio="MANUAL",Descripcion="Material elegido",Unidad="UND",Cantidad=2.50m,PrecioManual=80m,CodigoMonedaOrigen="PEN",CodigoTipoIGVOrigen="SIN_IGV",MotivoPrecioManual="Precio editado en detalle",NumeroNecesidad="NEC-A1",TipoServicio=new string('N',100)}}};
    object PreviousDetail(string? format, string unit) => new
    {
        ClienteId=1, TiendaId=1, TipoAtencion="INVITACION", Descripcion="Partida manual de prueba", DetalleNeto=true,
        Revision=new {TipoFormato=format, FechaEmision="2026-11-05", CodigoMoneda="PEN", CodigoTipoIGV="SIN_IGV"},
        Partidas=new[] {new {OrigenPrecio="MANUAL", Descripcion="Trabajo manual", Unidad=unit, Cantidad=2m,
            PrecioManual=10m, CodigoMonedaOrigen="PEN", CodigoTipoIGVOrigen="SIN_IGV", MotivoPrecioManual="Precio acordado",
            NumeroNecesidad="IGNORAR", TipoServicio="IGNORAR"}}
    };
    await ExpectFailure(()=>Save(connection,PreviousDetail(null,"UND")),"tipo de formato","SQL exige formato para registrar partidas");
    await ExpectFailure(()=>Save(connection,PreviousDetail("NUEVO","UND")),"material","SQL exige material para el formato Nuevo");
    await ExpectFailure(()=>Save(connection,PreviousDetail("ANTERIOR","NO-EXISTE")),"unidad","SQL valida el maestro de unidades para el formato Anterior");
    var previousBudget=await Save(connection,PreviousDetail("ANTERIOR","UND"));
    var previousRecord=await sapBudgets.GetAsync(actor,previousBudget.BudgetId,previousBudget.RevisionId,1,CancellationToken.None);
    Check(GestionServicios.Application.Budgets.BudgetRecord.Text(previousRecord!.Revision,"TipoFormato")=="ANTERIOR" &&
        Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.PresupuestoPartida WHERE RevisionId={previousBudget.RevisionId} AND MaterialId IS NULL AND Unidad=N'UND' AND NumeroNecesidad IS NULL AND TipoServicio IS NULL"))==1,
        "Formato Anterior guarda unidad y partida manual y recupera el formato de la revisión");
    var netBudget=await Save(connection,NetDetail(material));
    var byDetail=await sapBudgets.ListAsync(actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),"Material elegido",1,null,CancellationToken.None);
    Check(byDetail.Rows.Any(row=>row.BudgetId==netBudget.BudgetId),"El listado encuentra texto presente solo en la descripción de una partida");
    Check(Convert.ToString(await Scalar(connection,$"SELECT NumeroCotizacionCliente FROM dbo.PresupuestoRevision WHERE RevisionId={netBudget.RevisionId}"))==netBudget.Number,"El número de cotización se asigna con el número de presupuesto");
    Check(Convert.ToDecimal(await Scalar(connection,$"SELECT BaseImponible FROM dbo.PresupuestoPartida WHERE RevisionId={netBudget.RevisionId}"))==200m&&Convert.ToDecimal(await Scalar(connection,$"SELECT Total FROM dbo.PresupuestoRevision WHERE RevisionId={netBudget.RevisionId}"))==236m,"Detalle guarda precio neto editado, subtotal cantidad por precio e IGV por separado");
    Check(Convert.ToString(await Scalar(connection,$"SELECT TipoServicio FROM dbo.PresupuestoPartida WHERE RevisionId={netBudget.RevisionId}"))==new string('N',100),"Detalle conserva el nombre completo del servicio sin truncar a sesenta caracteres");
    await ExpectFailure(()=>Save(connection,NetDetail(material,"CON_IGV")),"sin IGV","SQL exige tratamiento neto en el nuevo detalle");
    await ExpectFailure(()=>Save(connection,NetDetail(1)),"material","SQL rechaza una tarifa perteneciente a otro material");
    async Task<bool> DirectSelectable()
    {
        for(var choicePage=1;;choicePage++)
        {
            var choices=await sapBudgets.TariffsAsync(actor,1,new DateOnly(2026,11,5),"PEN",null,choicePage,CancellationToken.None);
            if(choices.Rows.Any(row=>row.TariffLineId==directPrice&&row.Price==123.45m))return true;
            if((long)choicePage*20>=choices.Total)return false;
        }
    }
    Check(await DirectSelectable(),"Presupuesto encuentra el precio agregado desde el material");
    var allPrices=await masters.MaterialTariffsAsync(actor,0,1,search:"%no-existe-hyt-9823%");
    Check(allPrices.Total==0&&allPrices.Rows.Count==0,"Tarifarios unificado respeta filtro sin coincidencias");
    var unified=await masters.MaterialTariffsAsync(actor,0,1);
    Check(unified.Total>0&&unified.Rows.Any(row=>row.GetProperty("Id").GetInt64()==directPrice)&&unified.Rows.All(row=>row.GetProperty("MaterialId").GetInt64()>0),"Tarifarios unificado incluye precio creado desde material y su identidad");
    await ExpectDomainFailure(()=>masters.SaveMaterialTariffAsync(actor,material,null,null,"SIN_IGV",null,9.50m,true),"ya tiene un tarifario","Una segunda tarifa directa para el mismo material se rechaza");
    var materialUsd=await MasterSave("materiales",new{Descripcion="Material en dólares",UnidadMedidaId=unit,EspecialidadId=specialization,Activo=true,ZonaIds=new[]{zone}});
    var usdOnly=await masters.SaveMaterialTariffAsync(actor,materialUsd,null,null,"SIN_IGV",null,9.50m,true);
    var usdRecord=await masters.GetAsync(GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find("partidas-tarifario")!,actor,usdOnly);
    Check(usdRecord!.Text("PrecioPEN")==""&&usdRecord.Text("PrecioUSD")!="","Tarifario permite solo dólares sin inventar precio en soles");
    await ExpectDomainFailure(()=>masters.SaveMaterialTariffAsync(actor,material,null,null,"SIN_IGV",null,null,true),"precio","Tarifario rechaza ambos importes vacíos");
    var directOriginal=Convert.FromBase64String(directRecord.Text("VersionFila"));
    await masters.SaveMaterialTariffAsync(actor,material,directPrice,directOriginal,"SIN_IGV",75.50m,20m,false);
    var directChanged=(await masters.GetAsync(GestionServicios.Application.Maintenance.MaintenanceDefinitions.Find("partidas-tarifario")!,actor,directPrice))!;
    Check(directChanged.Text("FechaActualizacion")!=""&&directChanged.Text("UsuarioActualizacion")!=""&&directChanged.Audit.Count==2&&directChanged.Text("Activo").Equals("false",StringComparison.OrdinalIgnoreCase),"Tarifario conserva registro propio y audita actualización e inactivación");
    Check(!await DirectSelectable(),"Presupuesto excluye el tarifario inactivo");
    await ExpectDomainFailure(()=>masters.SaveMaterialTariffAsync(actor,material,directPrice,directOriginal,"SIN_IGV",10m,null,true),"cambió","Tarifario directo protege cambios concurrentes");
    await ExpectDomainFailure(()=>masters.SaveMaterialTariffAsync(actor,material+999,directPrice,Convert.FromBase64String(directChanged.Text("VersionFila")),"SIN_IGV",10m,null,true),"material","Tarifario directo valida el material propietario");
    await ExpectDomainFailure(()=>masters.SaveMaterialTariffAsync(actor,material,null,null,"SIN_IGV",1.234m,null,true),"decimales","SQL mantiene precisión de dos decimales en tarifario simple");
    await ExpectDomainFailure(()=>masters.SaveMaterialTariffAsync(actor,material,price,Convert.FromBase64String(priceRecord.Text("VersionFila")),"SIN_IGV",10m,null,true),"no permite","Tarifario simple no modifica publicaciones convencionales protegidas");
    const string emergencyType = "EMERGENCIA", invitationType = "INVITACION";
    var parallelNumbers = await Task.WhenAll(Enumerable.Range(0, 6).Select(async _ =>
    {
        await using var concurrent = new SqlConnection(localConnection + "Initial Catalog=" + testDatabase + ";");
        await concurrent.OpenAsync();
        return (await Save(concurrent, Payload([]))).Number;
    }));
    Check(parallelNumbers.Distinct().Count() == 6 && parallelNumbers.All(number => Regex.IsMatch(number, @"^PS [0-9]{6,19}$")),
        "Altas concurrentes de emergencia reciben numeros PS distintos");
    var lastBudgetNumber = await companyRepository.GetLastBudgetNumberAsync(actor, emergencyType, CancellationToken.None);
    var lastInvitationNumber = await companyRepository.GetLastBudgetNumberAsync(actor, invitationType, CancellationToken.None);
    await ExpectDomainFailure(() => companyRepository.SaveNextBudgetNumberAsync(actor, emergencyType, lastBudgetNumber, "Retroceso", CancellationToken.None),
        "superar", "El ajuste rechaza un valor igual al contador de la serie");
    await ExpectDomainFailure(() => companyRepository.SaveNextBudgetNumberAsync("usuario-inexistente", emergencyType, lastBudgetNumber + 1, "Sin permiso", CancellationToken.None),
        "permiso", "El ajuste exige permiso de configuracion en SQL");
    await ExpectDomainFailure(() => companyRepository.SaveNextBudgetNumberAsync(actor, emergencyType, lastBudgetNumber + 1, " ", CancellationToken.None),
        "motivo", "El ajuste exige motivo en SQL");
    var configuredNext = Math.Max(lastBudgetNumber, lastInvitationNumber) + 50;
    const string adjustmentReason = "Inicio de la nueva serie";
    await companyRepository.SaveNextBudgetNumberAsync(actor, emergencyType, configuredNext, adjustmentReason, CancellationToken.None);
    Check(await companyRepository.GetLastBudgetNumberAsync(actor, invitationType, CancellationToken.None) == lastInvitationNumber,
        "El ajuste de PS deja intacto el contador PPTO");
    var budgetNumberAudit = (await companyRepository.GetAsync(actor, 1, CancellationToken.None))!.Audit
        .Single(item => item.Changes?.Contains("SiguienteCorrelativoNuevo") == true);
    using var adjustmentJson = JsonDocument.Parse(budgetNumberAudit.Changes!);
    var auditedReason = Convert.ToString(await Scalar(connection,
        "SELECT TOP (1) evento.Motivo FROM dbo.EventoAuditoria AS evento WHERE evento.Accion=N'AJUSTAR_CORRELATIVO_PRESUPUESTO' ORDER BY evento.EventoId DESC"));
    Check(auditedReason == adjustmentReason &&
        adjustmentJson.RootElement.GetProperty("TipoAtencion").GetString() == emergencyType &&
        adjustmentJson.RootElement.GetProperty("SiguienteCorrelativoAnterior").GetInt64() == lastBudgetNumber + 1 &&
        adjustmentJson.RootElement.GetProperty("SiguienteCorrelativoNuevo").GetInt64() == configuredNext,
        "El ajuste registra la serie, los valores y el motivo");
    await companyRepository.SaveNextBudgetNumberAsync(actor, invitationType, configuredNext, "Inicio de PPTO", CancellationToken.None);
    var budgetAfterAdjustment = await Save(connection, Payload([]));
    var invitationAfterAdjustment = await Save(connection, Payload([], attention: invitationType));
    Check(budgetAfterAdjustment.Number == $"PS {configuredNext:D6}" &&
          invitationAfterAdjustment.Number == $"PPTO {configuredNext:D6}",
        "Cada serie consume su propio correlativo configurado aunque tengan el mismo numero");
    await ExpectFailure(() => Save(connection, Payload([], attention: invitationType), budgetAfterAdjustment),
        "tipo no puede cambiar", "Un presupuesto numerado conserva el tipo de su serie");
    await ExpectDomainFailure(() => companyRepository.SaveNextBudgetNumberAsync(actor, emergencyType, configuredNext, "Pantalla desactualizada", CancellationToken.None),
        "superar", "Tras emitir el presupuesto se rechaza un ajuste basado en una consulta anterior");
    var seriesTable = (await File.ReadAllTextAsync(Path.Combine(sources, "Tablas/PresupuestoCorrelativoSerie.sql")))
        .Replace("SistemaWebHYT", testDatabase, StringComparison.Ordinal);
    foreach (var batch in Regex.Split(seriesTable, @"^[ 	]*GO[ 	]*
?$", RegexOptions.Multiline | RegexOptions.IgnoreCase))
        if (!string.IsNullOrWhiteSpace(batch)) await Execute(connection, batch);
    Check(await companyRepository.GetLastBudgetNumberAsync(actor, emergencyType, CancellationToken.None) == configuredNext &&
          await companyRepository.GetLastBudgetNumberAsync(actor, invitationType, CancellationToken.None) == configuredNext,
        "Reaplicar la tabla de series conserva los contadores configurados");
    var priorNumbers=Convert.ToString(await Scalar(connection,"SELECT p.PresupuestoId,p.NumeroPresupuesto FROM dbo.Presupuesto AS p ORDER BY p.PresupuestoId FOR JSON PATH"));
    var migrationText=(await File.ReadAllTextAsync(Path.Combine(sources,"Script/026_NumeroPresupuestoMensual.sql"))).Replace("SistemaWebHYT",testDatabase,StringComparison.Ordinal);
    foreach(var batch in Regex.Split(migrationText,@"^[ \t]*GO[ \t]*(?:--[^\r\n]*)?\r?$",RegexOptions.Multiline|RegexOptions.IgnoreCase))if(!string.IsNullOrWhiteSpace(batch))await Execute(connection,batch);
    Check(priorNumbers==Convert.ToString(await Scalar(connection,"SELECT p.PresupuestoId,p.NumeroPresupuesto FROM dbo.Presupuesto AS p ORDER BY p.PresupuestoId FOR JSON PATH")),"Reaplicar migración conserva números asignados e identificadores");

    await Execute(connection,"CREATE USER hyt_test_executor WITHOUT LOGIN; ALTER ROLE hyt_app_executor ADD MEMBER hyt_test_executor;");
    await Execute(connection,$"EXECUTE AS USER=N'hyt_test_executor'; EXEC dbo.spu_MantZona_Guardar @UsuarioId=N'{actor}',@CorrelacionId='66666666-6666-6666-6666-666666666666',@Datos=N'{{\"Descripcion\":\"Prueba permisos secuencia\",\"Activo\":true}}'; REVERT;");
    Check(true,"Rol SQL limitado ejecuta numeración automática por cadena de propiedad");
    var lostBudget=await Save(connection,Payload([Manual()]));
    await ExpectFailure(() => State(connection,lostBudget,"CANCELADO"),"Solo puedes marcar","Registrado no admite No Ganada");
    await ExpectFailure(() => State(connection,lostBudget,"ENVIADO",withDate:false),"fecha","Enviada exige fecha en SQL");
    lostBudget=await State(connection,lostBudget,"ENVIADO",null);
    await ExpectFailure(() => State(connection,lostBudget,"ENVIADO"),"Solo puedes marcar","Enviada no admite un segundo envío");
    await ExpectFailure(() => State(connection,lostBudget,"CANCELADO",withDate:false),"fecha","No Ganada exige fecha en SQL");
    lostBudget=await State(connection,lostBudget,"CANCELADO"," \t");
    Check((await repository.GetAsync(actor,lostBudget.BudgetId,null,1,default))!.Text("EstadoComercial")=="CANCELADO" &&
        Convert.ToInt32(await Scalar(connection,$"""
            SELECT COUNT(DISTINCT EstadoNuevo) FROM dbo.EventoAuditoria
            WHERE Entidad=N'PresupuestoRevision' AND RegistroId=N'{lostBudget.RevisionId}'
                AND EstadoNuevo IN (N'ENVIADO',N'CANCELADO') AND FechaEvento='2026-11-03' AND Motivo IS NULL
            """))==2,
        "Enviada y No Ganada guardan sus fechas de evento con observación nula o en blanco");
    var firmaCompany=(await companyRepository.GetAsync(actor,1,CancellationToken.None))!;
    var firmaVersion=Convert.FromBase64String(firmaCompany.Text("VersionFila"));
    var firmaPayload=JsonSerializer.Serialize(new{NombreOriginal="firma.png",ClaveAlmacenamiento="ConfigHYT/Firma/"+new string('a',32)+".png",TipoContenido="image/png",TamanoBytes=100,SHA256=new string('A',64)});
    await ExpectDomainFailure(()=>companyRepository.SaveSignatureAsync("usuario-inexistente",firmaPayload,firmaVersion,CancellationToken.None),"permiso","Firma SQL exige permiso de edición de configuración");
    await companyRepository.SaveSignatureAsync(actor,firmaPayload,firmaVersion,CancellationToken.None);
    var firmaStored=(await companyRepository.GetAsync(actor,1,CancellationToken.None))!;
    Check(firmaStored.Text("FirmaPresupuestoJson")==firmaPayload&&firmaStored.Audit.Any(row=>row.Action=="ACTUALIZAR_FIRMA"),"Firma conserva metadatos R2 y auditoría en SQL");
    await ExpectDomainFailure(()=>companyRepository.SaveSignatureAsync(actor,firmaPayload,firmaVersion,CancellationToken.None),"configuración","Firma protege la versión original de configuración");
    await ExpectDomainFailure(()=>companyRepository.SaveSignatureAsync(actor,firmaPayload.Replace("image/png","image/svg+xml"),Convert.FromBase64String(firmaStored.Text("VersionFila")),CancellationToken.None),"válida","Firma SQL rechaza formato diferente a PNG/JPG");
    await companyRepository.SaveAsync(actor,JsonSerializer.Serialize(new{Ruc=firmaStored.Text("Ruc"),RazonSocial=firmaStored.Text("RazonSocial")}),Convert.FromBase64String(firmaStored.Text("VersionFila")),CancellationToken.None);
    Check((await companyRepository.GetAsync(actor,1,CancellationToken.None))!.Text("FirmaPresupuestoJson")==firmaPayload,"Guardar datos corporativos no borra firma configurada");
    var subtitleCompany=(await companyRepository.GetAsync(actor,1,CancellationToken.None))!;
    Check(subtitleCompany.Text("SubtituloCotizacion").Contains("hytserviciosg@gmail.com")&&subtitleCompany.Text("SubtituloCotizacion").Contains("rene_torres35@hotmail.com"),"Subtítulo inicial conserva texto completo y ambos correos indicados");
    await companyRepository.SaveAsync(actor,JsonSerializer.Serialize(new{Ruc=subtitleCompany.Text("Ruc"),RazonSocial=subtitleCompany.Text("RazonSocial"),SubtituloCotizacion="Subtítulo modificado de prueba"}),Convert.FromBase64String(subtitleCompany.Text("VersionFila")),CancellationToken.None);
    var subtitleChanged=(await companyRepository.GetAsync(actor,1,CancellationToken.None))!;
    Check(subtitleChanged.Text("SubtituloCotizacion")=="Subtítulo modificado de prueba"&&subtitleChanged.Audit.Any(row=>row.Changes?.Contains("SubtituloCotizacion")==true),"Subtítulo configurable se guarda y audita sin alterar firma");
    await ExpectDomainFailure(()=>companyRepository.SaveAsync(actor,JsonSerializer.Serialize(new{Ruc=subtitleChanged.Text("Ruc"),RazonSocial=subtitleChanged.Text("RazonSocial"),SubtituloCotizacion=new string('X',2001)}),Convert.FromBase64String(subtitleChanged.Text("VersionFila")),CancellationToken.None),"longitud","Subtítulo valida límite de 2000 caracteres en SQL");
    var autoCodes=await Save(connection,new{ClienteId=1,TiendaId=1,TipoAtencion="INVITACION",Descripcion="Códigos desde maestros",Revision=new{FechaEmision="2026-11-05",CodigoMoneda="PEN",CodigoTipoIGV="SIN_IGV"},Partidas=new[]{new{MaterialId=1,OrigenPrecio="MANUAL",CodigoInterno="FALSO",Posicion="FALSA",CentroSAPFICO="FALSO",Descripcion="Servicio",Unidad="UND",Cantidad=1,PrecioManual=10,CodigoMonedaOrigen="PEN",CodigoTipoIGVOrigen="SIN_IGV",MotivoPrecioManual="Prueba"}}});
    Check(Convert.ToString(await Scalar(connection,$"SELECT p.Posicion FROM dbo.PresupuestoPartida AS p WHERE p.RevisionId={autoCodes.RevisionId}"))==Convert.ToString(await Scalar(connection,"SELECT m.Posicion FROM dbo.ServicioMaterial AS m WHERE m.MaterialId=1")),"Posicion se toma del maestro de materiales e ignora dato manipulado");
    Check(Convert.ToString(await Scalar(connection,$"SELECT p.CentroSAPFICO FROM dbo.PresupuestoPartida AS p WHERE p.RevisionId={autoCodes.RevisionId}"))==Convert.ToString(await Scalar(connection,"SELECT t.CentroSAPFICO FROM dbo.Tienda AS t WHERE t.TiendaId=1")),"Centro SAP FICO se obtiene de la tienda e ignora dato manipulado");
    await Execute(connection,$"UPDATE dbo.PresupuestoPartida SET CentroSAPFICO=NULL WHERE RevisionId={autoCodes.RevisionId};");
    var ficoFallback=(await sapBudgets.GetAsync(actor,autoCodes.BudgetId,autoCodes.RevisionId,1,CancellationToken.None))!;
    var masterFico=Convert.ToString(await Scalar(connection,"SELECT t.CentroSAPFICO FROM dbo.Tienda AS t WHERE t.TiendaId=1"));
    Check(ficoFallback.Data.GetProperty("Partidas")[0].GetProperty("CentroSAPFICO").GetString()==masterFico,"Consulta completa FICO vacío de presupuesto anterior desde su tienda");
    Check(await Scalar(connection,$"SELECT p.CentroSAPFICO FROM dbo.PresupuestoPartida AS p WHERE p.RevisionId={autoCodes.RevisionId}") is DBNull,"Respaldo FICO de consulta no modifica partidas históricas");
    await Execute(connection,$"UPDATE dbo.PresupuestoPartida SET CentroSAPFICO=N'FICO-HISTORICO' WHERE RevisionId={autoCodes.RevisionId};");
    var ficoHistorical=(await sapBudgets.GetAsync(actor,autoCodes.BudgetId,autoCodes.RevisionId,1,CancellationToken.None))!;
    Check(ficoHistorical.Data.GetProperty("Partidas")[0].GetProperty("CentroSAPFICO").GetString()=="FICO-HISTORICO","Consulta conserva FICO histórico cuando ya tiene valor");
    var contactStore=await MasterSave("tiendas",new{ClienteId=1,Nombre="Tienda para contacto presupuesto",Activo=true});
    var contactBudget=await Save(connection,Payload([Manual()],store:contactStore));
    var noStoreContacts=(await sapBudgets.GetAsync(actor,contactBudget.BudgetId,contactBudget.RevisionId,1,CancellationToken.None))!;
    Check(noStoreContacts.Text("ContactosTienda")=="","Sin contactos de tienda no toma un responsable interno ni inventa nombre");
    await MasterSave("contactos",new{ClienteId=1,TiendaId=contactStore,Nombre="Encargado Tienda",Activo=true});
    await MasterSave("contactos",new{ClienteId=1,TiendaId=contactStore,Nombre="Contacto inactivo",Activo=false});
    await Execute(connection, """
        INSERT INTO dbo.ContactoCliente (ClienteId, TiendaId, Nombre, Activo, UsuarioRegistro)
        VALUES (1, NULL, N'Contacto general histórico', 1, N'sql-test-editor');
        """);
    await MasterSave("contactos",new{ClienteId=1,TiendaId=1,Nombre="Contacto de otra tienda",Activo=true});
    var oneStoreContact=(await sapBudgets.GetAsync(actor,contactBudget.BudgetId,contactBudget.RevisionId,1,CancellationToken.None))!;
    Check(oneStoreContact.Text("ContactosTienda")=="Encargado Tienda","Presupuesto recupera solo contacto activo de su tienda y cliente");
    await MasterSave("contactos",new{ClienteId=1,TiendaId=contactStore,Nombre="Coordinador Tienda",Activo=true});
    var manyStoreContacts=(await sapBudgets.GetAsync(actor,contactBudget.BudgetId,contactBudget.RevisionId,1,CancellationToken.None))!;
    Check(manyStoreContacts.Text("ContactosTienda")=="Encargado Tienda / Coordinador Tienda","Varios contactos activos de tienda se presentan ordenados sin elegir uno arbitrariamente");
    Check(Convert.ToString(await Scalar(connection,"SELECT dbo.fn_ArchivoSegmento(N'OC 001/A')"))=="OC_001_A","SQL genera el mismo segmento seguro para carpeta por número");
    var folderBudget=await Save(connection,Payload([Manual()],attention:"INVITACION"));
    folderBudget=await State(connection,folderBudget,"ENVIADO");
    var folderOperation=Guid.NewGuid();
    var folderOcData=new {RevisionId=folderBudget.RevisionId,NumeroOCCliente="OC 001/A",Posicion="010",FechaEmisionOC="2026-11-06",FechaRecepcionOC="2026-11-06",Observacion="Servicio de prueba",Adjunto=new{NombreOriginal="oc.pdf",ClaveAlmacenamiento="OCCliente/OC_001_A/"+folderOperation.ToString("N")+".pdf",TipoContenido="application/pdf",TamanoBytes=15,SHA256=new string('A',64)}};
    var folderOcId=await SaveDocument(connection,"OC",folderBudget.BudgetId,folderBudget.HeaderVersion,folderOcData,folderOperation);
    Check(folderOcId>0,"OC SQL acepta adjunto en carpeta derivada de su número externo");
    var folderBudgetVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={folderBudget.BudgetId}"))!;
    await SaveDocument(connection,"EJECUCION",folderBudget.BudgetId,folderBudgetVersion,
        new{Responsable="Técnico",FechaInicioReal="2026-11-05",FechaTerminoReal="2026-11-06"},Guid.NewGuid());
    var folderOcVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={folderOcId}"))!;
    var folderConfirmationOperation=Guid.NewGuid();
    var folderConfirmation=new{FechaConfirmacion="2026-11-06",NumeroConfirmacion="CONF/001",Adjunto=new{NombreOriginal="confirmacion.pdf",ClaveAlmacenamiento="ConfirmacionCliente/CONF_001/"+folderConfirmationOperation.ToString("N")+".pdf",TipoContenido="application/pdf",TamanoBytes=15,SHA256=new string('A',64)}};
    var folderConfirmationId=await SaveDocument(connection,"CONFIRMACION",folderOcId,folderOcVersion,folderConfirmation,folderConfirmationOperation);
    Check(folderConfirmationId>0,"Confirmación SQL acepta carpeta por su número y mantiene vínculo a OC");
    var ocWithGuide=await documents.ListAsync(ocKind,actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),"OC-000A/01",1,null,null,CancellationToken.None);
    Check(ocWithGuide.Rows.Count==1&&ocWithGuide.Rows[0].GetProperty("GuiaId").GetInt64()==inviteGuide.Id&&ocWithGuide.Rows[0].GetProperty("NumeroGuia").GetString()=="INV-0008C"&&ocWithGuide.Rows[0].GetProperty("AdjuntosGuia").GetInt64()==1,"Listado SQL OC incluye guía del presupuesto y cuenta de adjuntos vigentes");
    var kpiPrefix="KPI-"+Guid.NewGuid().ToString("N");
    var kpiBudgets=new List<BudgetVersion>();
    for(var index=0;index<25;index++)
    {
        var sample=await Save(connection,Payload([Manual()],description:kpiPrefix,attention:index%2==0?"EMERGENCIA":"INVITACION"));
        if(index<5)sample=await State(connection,sample,"ENVIADO");
        kpiBudgets.Add(sample);
    }
    var kpiStart=DateTimeOffset.UtcNow.AddDays(-1);var kpiEnd=DateTimeOffset.UtcNow.AddDays(1);
    var kpiFirst=await repository.ListAsync(actor,kpiStart,kpiEnd,kpiPrefix,1,null,CancellationToken.None);
    var kpiSecond=await repository.ListAsync(actor,kpiStart,kpiEnd,kpiPrefix,2,null,CancellationToken.None);
    Check(kpiFirst.Total==25&&kpiFirst.Rows.Count==20&&kpiSecond.Rows.Count==5&&kpiFirst.StateCounts!.Values.Sum()==25&&kpiSecond.StateCounts!["BORRADOR"]==20,"KPI SQL presupuesto cuenta todos los registros y conserva paginación de 20");
    var kpiFiltered=await repository.ListAsync(actor,kpiStart,kpiEnd,kpiPrefix,1,"BORRADOR",CancellationToken.None,type:"EMERGENCIA",pendingGuide:true,pendingOrder:true);
    Check(kpiFiltered.Total==10&&kpiFiltered.StateCounts!.Values.Sum()==13&&kpiFiltered.Rows.All(row=>row.Type=="EMERGENCIA"&&!row.GuideId.HasValue&&!row.PurchaseOrderId.HasValue),"SQL combina tipo y pendientes; KPI conserva distribución previa al selector Estado");
    for(var index=0;index<21;index++)
    {
        var sample=index<5?kpiBudgets[index]:await State(connection,kpiBudgets[index],"ENVIADO");
        await SaveDocument(connection,"OC",sample.BudgetId,sample.HeaderVersion,new{RevisionId=sample.RevisionId,NumeroOCCliente=kpiPrefix+"-"+index,Posicion="010",FechaEmisionOC="2026-11-06",FechaRecepcionOC="2026-11-06",Observacion="Servicio de prueba"},Guid.NewGuid());
    }
    var kpiOc=await documents.ListAsync(ocKind,actor,kpiStart,kpiEnd,kpiPrefix,1,null,null,CancellationToken.None,pendingConfirmation:true,pendingInvoice:true);
    var kpiOcSecond=await documents.ListAsync(ocKind,actor,kpiStart,kpiEnd,kpiPrefix,2,null,null,CancellationToken.None,pendingConfirmation:true,pendingInvoice:true);
    Check(kpiOc.Total==21&&kpiOc.Rows.Count==20&&kpiOcSecond.Rows.Count==1&&kpiOc.StateCounts!.Values.Sum()==21,"KPI OC y filtros pendientes cuentan 21 documentos con paginación SQL");
    var kpiWithoutOc=await repository.ListAsync(actor,kpiStart,kpiEnd,kpiPrefix,1,null,CancellationToken.None,pendingOrder:true);
    Check(kpiWithoutOc.Total==4&&kpiWithoutOc.StateCounts!.Values.Sum()==4,"Pendiente OC excluye presupuestos que ya tienen orden registrada");
    var rollbackBudget=await Save(connection,Payload([Manual()]));
    rollbackBudget=await State(connection,rollbackBudget,"ENVIADO");
    var rollbackOc=await SaveDocument(connection,"OC",rollbackBudget.BudgetId,rollbackBudget.HeaderVersion,new{RevisionId=rollbackBudget.RevisionId,NumeroOCCliente="CONF-ROLLBACK",Posicion="010",FechaEmisionOC="2026-11-06",FechaRecepcionOC="2026-11-06",Observacion="Servicio de prueba"},Guid.NewGuid());
    var rollbackParent=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={rollbackBudget.BudgetId}"))!;
    var preExecutionStatus=await OrderCommercialState(rollbackOc);
    Check(preExecutionStatus=="REGISTRADA","OC nueva se clasifica como Registrado");

    await ExpectFailure(()=>DocumentState("oc-cliente",rollbackOc,rollbackBudget.BudgetId,"TRABAJO_COMPLETADO"),"confirmación del cliente","OC sin confirmación ni ejecución informa el requisito correcto");
    await documents.SaveAsync(executionKind,actor,rollbackBudget.BudgetId,rollbackParent,JsonSerializer.Serialize(new{Responsable="Técnico",FechaInicioReal="2026-11-05",FechaTerminoReal="2026-11-06"}),Guid.NewGuid(),null,null,default);
    var executedOrder=await documents.ListAsync(ocKind,actor,kpiStart,kpiEnd,"CONF-ROLLBACK",1,"EJECUTADO",null,default);
    Check(executedOrder.Rows.Single().GetProperty("Id").GetInt64()==rollbackOc && await OrderCommercialState(rollbackOc)=="EJECUTADO",
        "Fecha de término real guardada en el presupuesto establece Ejecutado y permite filtrar la OC");
    await Execute(connection,"CREATE OR ALTER TRIGGER dbo.trg_TestConfirmationAuditFailure ON dbo.EventoAuditoria AFTER INSERT AS BEGIN IF EXISTS(SELECT 1 FROM inserted AS evento WHERE evento.Accion=N'CAMBIAR_ESTADO_AUTOMATICO' AND evento.Entidad=N'OrdenCompraCliente') THROW 51999,N'Fallo auditoría automática OC',1; END;");
    try
    {
        var rollbackVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={rollbackOc}"))!;
        await ExpectFailure(()=>SaveDocument(connection,"CONFIRMACION",rollbackOc,rollbackVersion,new{FechaConfirmacion="2026-11-06",NumeroConfirmacion="CONF-ROLLBACK"},Guid.NewGuid()),"Fallo auditoría","Error de auditoría revierte confirmación y cambio automático de OC");
        Check(Convert.ToString(await Scalar(connection,$"SELECT Estado FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={rollbackOc}"))=="REGISTRADA"&&Convert.ToInt64(await Scalar(connection,$"SELECT COUNT_BIG(1) FROM dbo.ConfirmacionFacturacion WHERE OrdenCompraId={rollbackOc}"))==0,"Fallo transaccional no deja confirmación parcial ni OC completada");
    }
    finally{await Execute(connection,"DROP TRIGGER dbo.trg_TestConfirmationAuditFailure;");}
    var invoiceWithoutExecutionBudget=await Save(connection,Payload([Manual()]));
    invoiceWithoutExecutionBudget=await State(connection,invoiceWithoutExecutionBudget,"ENVIADO");
    var invoiceWithoutExecutionOc=await SaveDocument(connection,"OC",invoiceWithoutExecutionBudget.BudgetId,invoiceWithoutExecutionBudget.HeaderVersion,new{RevisionId=invoiceWithoutExecutionBudget.RevisionId,NumeroOCCliente="OC-SIN-EJECUCION",Posicion="010",FechaEmisionOC="2026-11-06",FechaRecepcionOC="2026-11-06",Observacion="Servicio de prueba"},Guid.NewGuid());
    var invoiceWithoutExecutionVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={invoiceWithoutExecutionOc}"))!;
    var invoiceExecutionParent=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={invoiceWithoutExecutionBudget.BudgetId}"))!;
    await SaveDocument(connection,"EJECUCION",invoiceWithoutExecutionBudget.BudgetId,invoiceExecutionParent,
        new{Responsable="Técnico",FechaInicioReal="2026-11-05",FechaTerminoReal="2026-11-06"},Guid.NewGuid());
    await SaveDocument(connection,"CONFIRMACION",invoiceWithoutExecutionOc,invoiceWithoutExecutionVersion,new{FechaConfirmacion="2026-11-06",NumeroConfirmacion="CONF-SIN-EJECUCION"},Guid.NewGuid());
    invoiceWithoutExecutionVersion=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={invoiceWithoutExecutionOc}"))!;
    await ExpectFailure(()=>MarkInvoice(invoiceWithoutExecutionOc,invoiceWithoutExecutionVersion,Guid.NewGuid()),"guía registrada","OC completada y confirmada no factura sin guía");
    var invoiceGuideParent=(byte[])(await Scalar(connection,$"SELECT VersionFila FROM dbo.Presupuesto WHERE PresupuestoId={invoiceWithoutExecutionBudget.BudgetId}"))!;
    await SaveDocument(connection,"GUIA",invoiceWithoutExecutionBudget.BudgetId,invoiceGuideParent,new{FechaActa="2026-11-06",NumeroActa="GUIA-SIN-EJECUCION"},Guid.NewGuid());
    Check((await repository.GetAsync(actor,invoiceWithoutExecutionBudget.BudgetId,null,1,default))!.Text("EstadoComercial")=="LISTA_FACTURAR",
        "OC, guía y confirmación vigente dejan el presupuesto listo para facturar");
    var noExecutionMark=await MarkInvoice(invoiceWithoutExecutionOc,invoiceWithoutExecutionVersion,Guid.NewGuid());
    Check(noExecutionMark>0,"OC ejecutada con guía y confirmación permite Facturado");
    foreach (var entry in new[]
    {
        (Kind: ocKind, ParentId: invoiceWithoutExecutionBudget.BudgetId),
        (Kind: guideKind, ParentId: invoiceWithoutExecutionBudget.BudgetId),
        (Kind: GestionServicios.Application.Followup.DocumentKind.Resolve("confirmaciones"), ParentId: invoiceWithoutExecutionOc)
    })
    {
        var current = (await documents.GetAsync(entry.Kind, actor, null, entry.ParentId, 1, default))!;
        var document = current.Data.GetProperty("Documento");
        var id = document.GetProperty(GestionServicios.Application.Followup.DocumentFields.PrimaryKey(entry.Kind)).GetInt64();
        var fields = GestionServicios.Application.Followup.DocumentFields.For(entry.Kind)
            .ToDictionary(field => field.Name, field => (object?)document.GetProperty(field.Name));
        fields["MotivoCambio"] = "Actualizar adjuntos";
        byte[] ParentVersion() => current.Data.GetProperty("VersionPadre").GetBytesFromBase64();
        byte[] OriginalVersion() => current.Data.GetProperty("Documento").GetProperty("VersionFila").GetBytesFromBase64();
        Task<GestionServicios.Application.Followup.DocumentSaved> SaveAttachment(Guid operation)
            => documents.SaveAsync(entry.Kind, actor, entry.ParentId, ParentVersion(),
                JsonSerializer.Serialize(fields), operation, id, OriginalVersion(), default);
        void SetAttachment(Guid operation) => fields["Adjunto"] = new
        {
            NombreOriginal = "Adjunto de prueba.pdf", ClaveAlmacenamiento = operation.ToString("N") + ".pdf",
            TipoContenido = "application/pdf", TamanoBytes = 15, SHA256 = new string('A', 64)
        };

        var operation = Guid.NewGuid();
        SetAttachment(operation);
        var firstFile = (await SaveAttachment(operation)).FileId!.Value;
        current = (await documents.GetAsync(entry.Kind, actor, id, null, 1, default))!;
        fields["RetirarAdjuntos"] = new[] { firstFile };

        operation = Guid.NewGuid();
        SetAttachment(operation);
        var priorObservation = fields["Observacion"];
        fields["Observacion"] = "Cambio de datos facturados";
        await ExpectDomainFailure(() => SaveAttachment(operation), "solo puedes agregar o retirar adjuntos",
            "Facturado protege los datos del documento " + entry.Kind.Code);
        fields["Observacion"] = priorObservation;
        var replacement = (await SaveAttachment(operation)).FileId!.Value;
        Check(await filesRepository.GetAsync(entry.Kind, actor, firstFile, default) is null
            && await filesRepository.GetAsync(entry.Kind, actor, replacement, default) is not null,
            "Facturado permite retirar y reemplazar el adjunto de " + entry.Kind.Code);
    }
    var integralReport=await reportingRepository.ReportAsync(actor,"PRESUPUESTO",kpiStart,kpiEnd,1,CancellationToken.None,filters:new(Search:invoiceWithoutExecutionBudget.Number,State:"FACTURADA"));
    var integralRow=integralReport.Rows.Single();
    Check(integralRow.GetProperty("NumeroCliente").GetString()=="OC-SIN-EJECUCION"&&integralRow.GetProperty("Guia").GetString()=="GUIA-SIN-EJECUCION"&&integralRow.GetProperty("Confirmacion").GetString()=="CONF-SIN-EJECUCION"&&integralRow.GetProperty("NumeroComprobante").GetString()=="000012A"&&integralRow.GetProperty("TipoComprobante").GetString()=="01","Reporte de presupuesto integra OC, guía, confirmación y comprobante vigente con sus números");
    Check(new[]{"PresupuestoRegistro","OCRegistro","GuiaRegistro","ConfirmacionRegistro","FacturadoRegistro"}.All(key=>integralRow.GetProperty(key).ValueKind!=JsonValueKind.Null),"Reporte conserva fechas de registro de cada relación documental");
    var integralAll=await reportingRepository.ReportAsync(actor,"PRESUPUESTO",kpiStart,kpiEnd,1,CancellationToken.None,filters:new(Export:true));
    Check(integralAll.Rows.Count==integralAll.Total&&integralAll.Rows.Count>20&&integralAll.Amounts.Sum(row=>row.Count)==integralAll.Total,"Exportación SQL devuelve todos los resultados y totales completos por moneda");
    var reportPending=await reportingRepository.ReportAsync(actor,"PRESUPUESTO",kpiStart,kpiEnd,1,CancellationToken.None,filters:new(Type:"EMERGENCIA",PendingGuide:true,PendingOrder:true,Export:true));
    Check(reportPending.Rows.Count>0&&reportPending.Rows.All(row=>row.GetProperty("TipoAtencion").GetString()=="EMERGENCIA"&&row.GetProperty("Guia").ValueKind==JsonValueKind.Null&&row.GetProperty("NumeroCliente").ValueKind==JsonValueKind.Null),"Reporte aplica tipo y pendientes simultáneamente antes de totales y exportación");
    foreach(var stateCode in new[]{"REGISTRADA","EJECUTADO","CONFIRMADO","FACTURADO","CANCELADA"}){
        var stateReport=await reportingRepository.ReportAsync(actor,"OC_CLIENTE",kpiStart,kpiEnd,1,CancellationToken.None,filters:new(State:stateCode,Export:true));
        Check(stateReport.Rows.All(row=>row.GetProperty("Estado").GetString()==stateCode),"Reporte OC filtra estado vigente: "+stateCode);
    }
    var integralDash=await reportingRepository.DashboardAsync(actor,kpiStart,kpiEnd,CancellationToken.None);
    var coverage = integralDash.GetProperty("CoberturaPresupuesto");
    var acceptedRows = integralAll.Rows.Where(row => row.GetProperty("Estado").GetString() is "APROBADO" or "LISTA_FACTURAR" or "FACTURADA").ToArray();
    bool HasGuide(JsonElement row) => row.GetProperty("TipoGuia").GetString() == "Guía";
    bool HasOrder(JsonElement row) => row.GetProperty("EstadoOC").GetString() is { } state && state != "CANCELADA";
    Check(coverage.GetProperty("ConGuia").GetInt64() == acceptedRows.Count(HasGuide) &&
        coverage.GetProperty("ConOC").GetInt64() == acceptedRows.Count(HasOrder) &&
        coverage.GetProperty("ConAmbos").GetInt64() == acceptedRows.Count(row => HasGuide(row) && HasOrder(row)),
        "La cobertura de Inicio cuenta guía y OC vigentes únicamente en presupuestos aceptados");
    var restrictedCoverage = (await reportingRepository.DashboardAsync("sql-test-budget-only",kpiStart,kpiEnd,CancellationToken.None))
        .GetProperty("CoberturaPresupuesto");
    Check(restrictedCoverage.TryGetProperty("ConOC", out _) && !restrictedCoverage.TryGetProperty("ConGuia", out _) &&
        !restrictedCoverage.TryGetProperty("ConAmbos", out _), "Inicio omite la cobertura de guía sin su permiso y muestra la de OC autorizada");
    var pendingOcReport=await reportingRepository.ReportAsync(actor,"PRESUPUESTO",kpiStart,kpiEnd,1,CancellationToken.None,filters:new(PendingOrder:true));
    var pendingGuideReport=await reportingRepository.ReportAsync(actor,"PRESUPUESTO",kpiStart,kpiEnd,1,CancellationToken.None,filters:new(PendingGuide:true));
    var pendingInvoiceReport=await reportingRepository.ReportAsync(actor,"OC_CLIENTE",kpiStart,kpiEnd,1,CancellationToken.None,filters:new(PendingInvoice:true));
    Check(integralDash.GetProperty("PresupuestosSinOC").GetInt64()==pendingOcReport.Total&&integralDash.GetProperty("PresupuestosSinGuia").GetInt64()==pendingGuideReport.Total&&integralDash.GetProperty("PendientesFacturar").GetInt64()==pendingInvoiceReport.Total,"Pendientes del dashboard concilian con los nuevos filtros de reportes");
    var restrictedIntegral=await reportingRepository.ReportAsync("sql-test-budget-only","PRESUPUESTO",kpiStart,kpiEnd,1,CancellationToken.None,filters:new(Search:invoiceWithoutExecutionBudget.Number));
    Check(restrictedIntegral.Rows.Single().GetProperty("Guia").ValueKind==JsonValueKind.Null&&restrictedIntegral.Rows.Single().GetProperty("NumeroComprobante").ValueKind==JsonValueKind.Null,"Reporte presupuesto oculta referencias de módulos sin permiso");
    var selectionStart = new DateOnly(2026, 11, 1);
    var includedWorker = await workers.SaveWorkerAsync(actor, new(null, "SEL-01", "Personal incluido", "PLANILLA",
        selectionStart, true, null, false, null, null, MonthlySalary: 1200m, UpdatePosition: true,
        PaySettings: new(null, null, null, null, "QUINCENAL")), default);
    var excludedWorker = await workers.SaveWorkerAsync(actor, new(null, "SEL-02", "Personal excluido", "EXTERNO",
        selectionStart, true, null, false, null, null, MonthlySalary: 1000m, UpdatePosition: true,
        PaySettings: new(null, null, null, null, "QUINCENAL")), default);
    var selectionDraft = await payroll.PlanAsync(actor, "QUINCENAL", selectionStart, default);
    var payrollSelectionLines = selectionDraft.Filas.Select(row => new PayPlanLineInput
    {
        TrabajadorId = row.TrabajadorId, Base = row.Base, Ajustes = row.Ajustes, Incluido = false
    }).ToArray();
    var selectionPlanId = await payroll.SavePlanAsync(actor, "QUINCENAL", selectionStart, null, payrollSelectionLines, default);
    var emptySelection = await payroll.PlanAsync(actor, "QUINCENAL", selectionStart, default);
    await ExpectFailure(() => payroll.ConfirmPlanAsync(actor, "QUINCENAL", selectionStart, emptySelection.VersionFila!,
        selectionStart, "SELECCION QA", default), "al menos un trabajador", "Un período sin selección queda pendiente");
    payrollSelectionLines.Single(row => row.TrabajadorId == includedWorker).Incluido = true;
    await payroll.SavePlanAsync(actor, "QUINCENAL", selectionStart, emptySelection.VersionFila, payrollSelectionLines, default);
    var payableSelection = await payroll.PlanAsync(actor, "QUINCENAL", selectionStart, default);
    var payrollEvidence = new PaymentEvidence("Comprobantes de prueba", [
        new("cargo.pdf", $"PagoPlanilla/{selectionPlanId}/{Guid.NewGuid():N}.pdf", "application/pdf", 10, new string('A',64)),
        new("constancia.png", $"PagoPlanilla/{selectionPlanId}/{Guid.NewGuid():N}.png", "image/png", 20, new string('B',64))
    ]);
    await payroll.ConfirmPlanAsync(actor, "QUINCENAL", selectionStart, payableSelection.VersionFila!,
        selectionStart, "SELECCION QA", default, payrollEvidence);
    var paidSelection = await payroll.PlanAsync(actor, "QUINCENAL", selectionStart, default);
    Check(paidSelection.FechaPago == selectionStart && paidSelection.PlanId == selectionPlanId
        && paidSelection.Filas.Single(row => row.TrabajadorId == excludedWorker).Incluido == false
        && Convert.ToInt64(await Scalar(connection, "SELECT COUNT_BIG(1) FROM dbo.MovimientoPersonalHYT WHERE Referencia=N'SELECCION QA'")) == 1
        && Convert.ToInt64(await Scalar(connection, $"SELECT COUNT_BIG(1) FROM dbo.MovimientoPersonalHYT WHERE Referencia=N'SELECCION QA' AND TrabajadorId={includedWorker}")) == 1,
        "Confirmar cambia el estado a pagado y genera el pago únicamente para la persona incluida");
    Check(paidSelection.ObservacionPago == payrollEvidence.Observation &&
        paidSelection.AdjuntosPago?.SequenceEqual(payrollEvidence.Attachments) == true,
        "La confirmación de Planilla recupera observación y dos documentos privados");

    foreach (var (benefit, start, end, payment, folder) in new[]
    {
        ("GRATIF", new DateOnly(2026,1,1), new DateOnly(2026,6,30), new DateOnly(2026,7,1), "PagoGratificacion"),
        ("CTS", new DateOnly(2026,5,1), new DateOnly(2026,10,31), new DateOnly(2026,11,1), "PagoCTS")
    })
    {
        var draft = await payroll.PlanAsync(actor, benefit, start, default);
        Check(draft.Hasta == end && draft.Filas.Length > 0 &&
            draft.Filas.All(row => row.Tipo == "PLANILLA" && row.ImporteExtra == 0),
            $"{benefit} filtra planilla y precarga el período semestral sin ajustes regulares");
        Check(draft.Filas.Any(row => row.Base > 0),
            $"{benefit} respeta el importe inicial configurado para el beneficio");
        var beneficiary = draft.Filas[0].TrabajadorId;
        if (benefit == "CTS")
        {
            var ctsWorker = (await workers.WorkersAsync(actor, beneficiary, null, null, 1, default)).Single();
            var bankUpdate = new WorkerInput(ctsWorker.Id, ctsWorker.Document, ctsWorker.Name, ctsWorker.Kind,
                DateOnly.FromDateTime(ctsWorker.StartDate), ctsWorker.Active, ctsWorker.Version, false, null, null,
                CuentaCts: "004-000999-123456789", UpdateCtsAccount: true, BancoCts: "Interbank", CciCts: "00300123456789012345");
            await workers.SaveWorkerAsync(actor,bankUpdate,default);
            var differentBank = (await workers.WorkersAsync(actor, beneficiary, null, null, 1, default)).Single();
            Check(differentBank.BancoCts=="Interbank" && differentBank.CciCts=="00300123456789012345" &&
                differentBank.CuentaCts=="004-000999-123456789" && differentBank.Bank==ctsWorker.Bank && differentBank.Account==ctsWorker.Account,
                "Trabajadores guarda banco, cuenta y CCI CTS independientes de salarios");
            ctsWorker = differentBank;
            await workers.SaveWorkerAsync(actor, new(ctsWorker.Id, ctsWorker.Document, ctsWorker.Name, ctsWorker.Kind,
                DateOnly.FromDateTime(ctsWorker.StartDate), ctsWorker.Active, ctsWorker.Version, false, null, null,
                CuentaCts: "19100000000034", UpdateCtsAccount: true, BancoCts: "BCP", CciCts: "00219100000000000034"), default);
            Check((await workers.WorkersAsync(actor, beneficiary, null, null, 1, default)).Single().CuentaCts == "19100000000034",
                "La ficha del trabajador guarda y devuelve la cuenta CTS");
            var unsavedCts = await payroll.PlanAsync(actor, benefit, start, default);
            Check(unsavedCts.Filas.Single(row => row.TrabajadorId == beneficiary).CuentaCts == "19100000000034",
                "CTS muestra la cuenta del maestro antes de guardar la planificación");
        }
        var detail = draft.Filas.Select(row => new PayPlanLineInput
        {
            TrabajadorId = row.TrabajadorId,
            Incluido = row.TrabajadorId == beneficiary,
            Base = row.TrabajadorId == beneficiary ? 147.35m : 0m
        }).ToArray();
        var id = await payroll.SavePlanAsync(actor, benefit, start, null, detail, default);
        var benefitSaved = await payroll.PlanAsync(actor, benefit, start, default);
        var report = await payroll.ReportPlanAsync(actor, benefit, start, default);
        var storedPlanReport = await payroll.ReportPlansAsync(actor, benefit, start, end, null, draft.Filas[0].Nombre, default);
        Check(storedPlanReport.Single(row => row.PlanId == id) is { NumeroPlan: 1, Importe: 147.35m, Trabajadores: 1 },
            $"{benefit} aparece en reportes por tipo, período y trabajador con el importe guardado");
        Check(benefitSaved.NumeroPlan == 1 && report.NumeroPlan == 1 && id != benefitSaved.NumeroPlan,
            $"{benefit} tiene correlativo propio desde uno y conserva el identificador interno");
        Check(benefitSaved.PlanId == id && report.Filas.Single().Neto == 147.35m,
            $"{benefit} imprime el importe incluido y guardado");
        if (benefit == "GRATIF")
        {
            var batch = await payroll.ReadBatchAsync(actor, id, benefitSaved.VersionFila!, "GRATIF", default);
            Check(batch.Abonos is { Length: 1 } && batch.Abonos[0].TrabajadorId == beneficiary && batch.Abonos[0].Neto == 147.35m,
                "GRATIF exporta únicamente el importe guardado del personal incluido");
            await ExpectFailure(() => payroll.ReadBatchAsync(actor, id, benefitSaved.VersionFila!, "PLANILLA", default),
                "planificación cambió", "GRATIF no se exporta como Haberes de quinta categoría");
        }
        if (benefit == "CTS")
        {
            Check(report.Filas.Single() is { Banco: "BCP", Cuenta: "19100000000034", Cci: "00219100000000000034" },
                "CTS devuelve sus tres datos bancarios en el reporte");
            var batch = await payroll.ReadBatchAsync(actor, id, benefitSaved.VersionFila!, "CTS", default);
            Check(benefitSaved.Filas.Single(row => row.TrabajadorId == beneficiary).CuentaCts == "19100000000034" &&
                batch.Abonos is { Length: 1 } && batch.Abonos[0].Cuenta == "19100000000034" && batch.Abonos[0].Neto == 147.35m,
                "CTS exporta la cuenta CTS dedicada y el importe del detalle incluido");
        }
        if (payment <= DateOnly.FromDateTime(DateTime.UtcNow.AddHours(-5)))
        {
            var evidence = new PaymentEvidence("Abono semestral", [
                new("abono.pdf", $"{folder}/{id}/{Guid.NewGuid():N}.pdf", "application/pdf", 10, new string('C',64))
            ]);
            await payroll.ConfirmPlanAsync(actor, benefit, start, benefitSaved.VersionFila!, payment, $"PAGO {benefit} QA", default, evidence);
            var paid = await payroll.PlanAsync(actor, benefit, start, default);
            Check(paid.FechaPago == payment && paid.ObservacionPago == evidence.Observation &&
                paid.AdjuntosPago?.SequenceEqual(evidence.Attachments) == true, $"{benefit} confirma y conserva evidencia");
            await ExpectFailure(() => payroll.SavePlanAsync(actor, benefit, start, paid.VersionFila, detail, default),
                "pagada y cerrada", $"{benefit} confirmado queda en solo lectura");
        }
    }

    await Execute(connection, "UPDATE dbo.AspNetUsers SET PasswordHash=N'hash-fixture-admin',SecurityStamp=N'stamp-fixture-admin',ConcurrencyStamp=N'version-fixture-admin' WHERE Id=N'sql-test-editor';");
    // Firma: FRANCO LARA - 10/11/2026 | Compras y ventas: RUC, proveedores, saldos y vínculos.
    {
    var commercial = new GestionServicios.Infrastructure.Billing.SqlCommercialDocumentRepository(
        new GestionServicios.Infrastructure.SqlConnectionFactory(connection.ConnectionString));
    var companyRuc = Convert.ToString(await Scalar(connection, "SELECT Ruc FROM dbo.ConfiguracionHYT WHERE Id=1"))!;
    await Execute(connection,"UPDATE dbo.Cliente SET NumeroIdentificacion=N'20655555551',Activo=1 WHERE ClienteId=1;");
    var buyerDocument = "20655555551";
    GestionServicios.Application.Billing.CommercialDocument Purchase(string number, string ruc = "20699999991")
        => new("01", "F001", number, new DateOnly(2026,11,10), "PEN", ruc, "Proveedor XML de prueba", "Crédito", 118m,
            [new("ITEM-A", "Producto XML", "NIU", 1m, 100m, 100m)], 12m, "PEN", "022", null, null, []);
    foreach (var sales in new[] { false, true })
    {
        var emptyList = await commercial.ReadAsync(actor,sales,null,new DateOnly(2026,11,1),new DateOnly(2026,11,30),null,"HYT-QA-SIN-COINCIDENCIAS",1,null,null,default);
        Check(emptyList.GetProperty("Filas").GetArrayLength()==0,"La consulta sin coincidencias conserva el arreglo Filas en compras y ventas");
    }
    var seriesRepository = new GestionServicios.Infrastructure.Maintenance.SqlCompanySettingsRepository(
        new GestionServicios.Infrastructure.SqlConnectionFactory(connection.ConnectionString));
    Check((await seriesRepository.ListSeriesAsync(actor,default)).Count==0,
        "La consulta de configuración devuelve una colección vacía antes de agregar series");
    var noSeries=await commercial.ReadAsync(actor,true,null,null,null,null,null,1,null,null,default);
    Check(noSeries.GetProperty("SeriesComprobante").GetArrayLength()==0,
        "Emisión mantiene el arreglo de series vacío cuando todavía no se configuraron");
    await seriesRepository.AddSeriesAsync(actor,"01","FQA1",default);
    await seriesRepository.AddSeriesAsync(actor,"01","FQA2",default);
    await seriesRepository.AddSeriesAsync(actor,"03","BQA1",default);
    var configuredSeries = await seriesRepository.ListSeriesAsync(actor,default);
    Check(configuredSeries.Count(item=>item.Tipo=="01")==2 && configuredSeries.Any(item=>item.Tipo=="03"&&item.Serie=="BQA1"),
        "Configuración conserva múltiples series por tipo de comprobante");
    await ExpectDomainFailure(()=>seriesRepository.AddSeriesAsync(actor,"01","FQA1",default),"ya existe",
        "La configuración rechaza una serie duplicada para el mismo tipo");
    var seriesForEmission = await commercial.ReadAsync(actor,true,null,null,null,null,null,1,null,null,default);
    Check(seriesForEmission.GetProperty("SeriesComprobante").GetArrayLength()==3,
        "La consulta de emisión devuelve las series configuradas por tipo");
    await ExpectDomainFailure(()=>commercial.SaveAsync(actor,true,Purchase("QA-SERIE",buyerDocument),null,default),
        "serie configurada","El servidor valida la serie elegida en la emisión manual");
    await Execute(connection,"DELETE FROM dbo.SerieComprobanteHYT WHERE Serie IN(N'FQA1',N'FQA2',N'BQA1');");
    var purchaseId = await commercial.SaveAsync(actor,false,Purchase("100") with { FechaVencimiento=new DateOnly(2026,12,10) },null,default);
    var purchaseData = await commercial.ReadAsync(actor,false,purchaseId,null,null,null,null,1,null,null,default);
    var emptyPurchase = purchaseData.GetProperty("Documento");
    Check(emptyPurchase.GetProperty("FechaVencimiento").GetString()=="2026-12-10","El comprobante conserva su fecha de vencimiento.");
    Check(emptyPurchase.GetProperty("Pagos").GetArrayLength()==0 && emptyPurchase.GetProperty("Costos").GetArrayLength()==0 &&
        emptyPurchase.GetProperty("Presupuestos").GetArrayLength()==0 && purchaseData.GetProperty("OpcionesCosto").GetArrayLength()==0,
        "La provisión nueva conserva sus arreglos vacíos de pagos y vínculos");
    var purchaseVersion = emptyPurchase.GetProperty("VersionEdicion").GetString();
    var correctedPurchase = Purchase("100") with { VersionEdicion=purchaseVersion,FechaVencimiento=new DateOnly(2026,12,20),
        Detalle=[new("ITEM-A","Compra corregida","NIU",1m,100m,100m)] };
    Check(await commercial.SaveAsync(actor,false,correctedPurchase,purchaseId,default)==purchaseId,
        "La edición de compra mantiene el ID y permite corregir el registro completo");
    var purchaseAfterEdit = (await commercial.ReadAsync(actor,false,purchaseId,null,null,null,null,1,null,null,default)).GetProperty("Documento");
    Check(purchaseAfterEdit.GetProperty("Detalle")[0].GetProperty("Descripcion").GetString()=="Compra corregida" &&
        purchaseAfterEdit.GetProperty("FechaVencimiento").GetString()=="2026-12-20",
        "La compra corregida conserva sus partidas y vencimiento");
    await ExpectDomainFailure(()=>commercial.SaveAsync(actor,false,correctedPurchase,purchaseId,default),
        "El comprobante cambió","La edición de compra rechaza una versión obsoleta");
    var supplierHelp = await commercial.ReadAsync(actor,false,null,null,null,null,"20699999991",1,null,null,default);
    Check(supplierHelp.GetProperty("OpcionesProveedor").EnumerateArray().Any(row => row.GetProperty("DocumentoTercero").GetString()=="20699999991"),
        "La ayuda busca en el maestro al proveedor registrado");
    var initialSupplierHelp = await commercial.ReadAsync(actor,false,null,null,null,null,"",1,null,null,default);
    Check(initialSupplierHelp.GetProperty("OpcionesProveedor").GetArrayLength()>0,
        "La ayuda muestra proveedores activos al abrir sin escribir un filtro");
    Check(emptyPurchase.GetProperty("ImporteDetraccion").GetDecimal()==14.16m &&
        emptyPurchase.GetProperty("DetraccionDocumento").GetDecimal()==14.16m &&
        emptyPurchase.GetProperty("NombreDetraccion").GetString()=="Comisión mercantil",
        "La compra manual calcula 12 por ciento sobre 118 y conserva el código del catálogo");
    var providerAuto = purchaseData.GetProperty("Documento").GetProperty("ProveedorId").GetInt64();
    Check(providerAuto>0,"La provisión crea el proveedor automáticamente");
    var purchaseSecond = await commercial.SaveAsync(actor,false,Purchase("101"),null,default);
    Check((await commercial.ReadAsync(actor,false,purchaseSecond,null,null,null,null,1,null,null,default))
        .GetProperty("Documento").GetProperty("ProveedorId").GetInt64()==providerAuto,"Otra factura reutiliza el código del proveedor por RUC");
    await ExpectDomainFailure(()=>commercial.SaveAsync(actor,false,Purchase("100"),null,default),"ya se registró","No se duplica una factura de compra");
    await Execute(connection, $"UPDATE dbo.ProveedorHYT SET CuentaDetracciones='00012345678' WHERE ProveedorId={providerAuto};");
    var restrictedWithholdingRows = await commercial.ReadWithholdingsAsync(actor, "PENDIENTE", "20699999991", null, 1, default, includeAccount: true);
    Check(restrictedWithholdingRows.GetArrayLength() > 0 && restrictedWithholdingRows.EnumerateArray().All(row => !row.TryGetProperty("CuentaDetracciones", out _)),
        "SQL protege la cuenta de detracciones en el listado sin permiso bancario");
    await Execute(connection, "INSERT INTO dbo.RolPermiso(RoleId,CodigoPermiso) VALUES (N'HYT-ADMIN',N'PROVEEDORES.CUENTA');");
    try
    {
        var authorizedWithholdingRows = await commercial.ReadWithholdingsAsync(actor, "PENDIENTE", "20699999991", null, 1, default, includeAccount: true);
        Check(authorizedWithholdingRows.EnumerateArray().Single(row => row.GetProperty("ComprobanteId").GetInt64() == purchaseId)
            .GetProperty("CuentaDetracciones").GetString() == "00012345678",
            "SQL vincula la cuenta de detracciones al proveedor del comprobante y conserva ceros");
    }
    finally
    {
        await Execute(connection, "DELETE FROM dbo.RolPermiso WHERE RoleId=N'HYT-ADMIN' AND CodigoPermiso=N'PROVEEDORES.CUENTA';");
    }
    var pendingWithholdings=await commercial.ReadWithholdingsAsync(actor,"PENDIENTE","20699999991",null,1,default);
    Check(pendingWithholdings.EnumerateArray().Any(row=>row.GetProperty("ComprobanteId").GetInt64()==purchaseId),
        "La bandeja de detracciones encuentra los pendientes del proveedor");
    await commercial.PayAsync(actor,purchaseId,false,new DateOnly(2026,11,10),103.84m,"ABONO-1",default);
    await commercial.PayAsync(actor,purchaseId,true,new DateOnly(2026,11,10),14.16m,"CONSTANCIA-1",default);
    await commercial.PayAsync(actor,purchaseId,true,new DateOnly(2026,11,10),14.16m,"CONSTANCIA-1",default);
    Check(Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.ComprobanteHYTPago WHERE ComprobanteId={purchaseId}"))==2,
        "Pago y detracción se registran por separado y el reintento no duplica el pago");
    await ExpectDomainFailure(()=>commercial.PayAsync(actor,purchaseId,false,new DateOnly(2026,11,10),1m,"EXCESO",default),
        "saldo","El pago al proveedor respeta el neto de detracción");
    var paidPurchase=(await commercial.ReadAsync(actor,false,purchaseId,null,null,null,null,1,null,null,default)).GetProperty("Documento");
    await ExpectDomainFailure(()=>commercial.SaveAsync(actor,false,Purchase("100") with {
        VersionEdicion=paidPurchase.GetProperty("VersionEdicion").GetString(),Importe=10m,
        Detalle=[new("ITEM-A","Compra inferior a pagos","NIU",1,8.47m,8.47m)]
    },purchaseId,default),"pagos ya registrados","La edición de compra conserva la coherencia con abonos existentes");
    await ExpectDomainFailure(()=>commercial.DeleteAsync(actor,false,purchaseId,paidPurchase.GetProperty("VersionEdicion").GetString()!,default),
        "pagos","La eliminación bloquea compras con abonos o detracciones pagadas");
    var paidWithholdings=await commercial.ReadWithholdingsAsync(actor,"PAGADA","20699999991","CONSTANCIA-1",1,default);
    Check(paidWithholdings.EnumerateArray().Any(row=>row.GetProperty("ComprobanteId").GetInt64()==purchaseId &&
        row.GetProperty("Saldo").GetDecimal()==0),"El pago deja la detracción pagada y permite buscar por operación");
    var commercialBudget = await Save(connection,Payload([Manual()],description:"Presupuesto vinculado a comprobantes"));
    var commercialBudget2 = await Save(connection,Payload([Manual()],description:"Segundo presupuesto vinculado a comprobantes"));
    var salesBudgetMatches = (await commercial.ReadAsync(actor,true,null,null,null,null,"Segundo presupuesto",1,1,null,default))
        .GetProperty("OpcionesPresupuesto").EnumerateArray().ToArray();
    Check(salesBudgetMatches.Length == 0,
        "La ayuda de ventas excluye un presupuesto sin OC aunque coincida la descripción");
    await commercial.LinkAsync(actor,false,purchaseId,[],commercialBudget.BudgetId,"Costo desde la provisión",50m,default);
    var commercialCostId=Convert.ToInt64(await Scalar(connection,$"SELECT CostoProveedorId FROM dbo.ComprobanteHYTCosto WHERE ComprobanteId={purchaseId}"));
    await commercial.LinkAsync(actor,false,purchaseId,[commercialCostId],null,null,null,default);
    Check(Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.ComprobanteHYTCosto WHERE ComprobanteId={purchaseId}"))==1,
        "Registrar costo desde una compra deja un vínculo único");
    await ExpectDomainFailure(()=>commercial.LinkAsync(actor,false,purchaseSecond,[commercialCostId],null,null,null,default),
        "disponibles","Un costo ya vinculado no se asocia a otra factura");
    var workOne=await payroll.SaveCostAsync(actor,new(Guid.NewGuid(),commercialBudget.BudgetId,providerAuto,"Trabajo ya registrado uno",40m,"PEN",null),default);
    var workTwo=await payroll.SaveCostAsync(actor,new(Guid.NewGuid(),commercialBudget2.BudgetId,providerAuto,"Trabajo ya registrado dos",50m,"PEN",null),default);
    var availableWork = (await commercial.ReadAsync(actor,false,purchaseSecond,null,null,null,"registrado uno",1,null,null,default))
        .GetProperty("OpcionesCosto");
    Check(availableWork.EnumerateArray().Single().GetProperty("CostoProveedorId").GetInt64() == workOne,
        "La búsqueda por descripción devuelve únicamente el trabajo disponible que coincide");
    await commercial.LinkAsync(actor,false,purchaseSecond,[workOne,workTwo],null,null,null,default);
    foreach (var purchase in new[] { purchaseId, purchaseSecond })
    {
        var unavailableWork = (await commercial.ReadAsync(actor,false,purchase,null,null,null,"registrado uno",1,null,null,default))
            .GetProperty("OpcionesCosto");
        Check(unavailableWork.GetArrayLength() == 0, "El buscador oculta trabajos ya vinculados en cualquier factura");
    }
    Check(Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.ComprobanteHYTCosto WHERE ComprobanteId={purchaseSecond}"))==2,
        "Una factura de compra se vincula con dos trabajos existentes del proveedor");
    var foreignDepositId=await commercial.SaveAsync(actor,false,
        Purchase("0098") with { Moneda="USD", MonedaDetraccion="PEN", ImporteDetraccion=53.5m },null,default);
    var foreignDeposit=(await commercial.ReadAsync(actor,false,foreignDepositId,null,null,null,null,1,null,null,default)).GetProperty("Documento");
    Check(foreignDeposit.GetProperty("ImporteDetraccion").GetDecimal()==53.5m &&
        foreignDeposit.GetProperty("DetraccionDocumento").GetDecimal()==14.16m &&
        foreignDeposit.GetProperty("MonedaDetraccion").GetString()=="PEN",
        "El depósito en otra moneda conserva el equivalente calculado sobre el total de compra");
    var purchaseForDelete=await commercial.SaveAsync(actor,false,Purchase("ELIMINAR-COMPRA"),null,default);
    var workForDelete=await payroll.SaveCostAsync(actor,new(Guid.NewGuid(),commercialBudget.BudgetId,providerAuto,"Trabajo liberado",25m,"PEN",null),default);
    await commercial.LinkAsync(actor,false,purchaseForDelete,[workForDelete],null,null,null,default);
    var purchaseForDeleteData=(await commercial.ReadAsync(actor,false,purchaseForDelete,null,null,null,null,1,null,null,default)).GetProperty("Documento");
    await commercial.DeleteAsync(actor,false,purchaseForDelete,purchaseForDeleteData.GetProperty("VersionEdicion").GetString()!,default);
    Check(Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.ComprobanteHYT WHERE ComprobanteId={purchaseForDelete}"))==0 &&
        Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.ComprobanteHYTCosto WHERE ComprobanteId={purchaseForDelete}"))==0 &&
        Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.CostoProveedorPresupuesto WHERE CostoProveedorId={workForDelete}"))==1,
        "Eliminar una compra retira sus vínculos y conserva los trabajos");
    var remainingWithholdings=await commercial.ReadWithholdingsAsync(actor,"PENDIENTE",null,null,1,default);
    Check(!remainingWithholdings.EnumerateArray().Any(row=>row.GetProperty("ComprobanteId").GetInt64()==purchaseForDelete),
        "Eliminar la compra también retira su detracción pendiente");

    var salesDocument=Purchase("200") with { DocumentoTercero=buyerDocument,NombreTercero="",ImporteDetraccion=0,
        Presupuestos=[commercialBudget.BudgetId,commercialBudget2.BudgetId] };
    var factoringDeleteId=await commercial.SaveAsync(actor,true,salesDocument with {Numero="ELIMINAR-FACTORING",Presupuestos=[]},null,default);
    await Execute(connection,$"""
        INSERT INTO dbo.FactoringLoteHYT(Financiera,FechaNegociacion,Porcentaje,Moneda,OperacionId,Huella,UsuarioRegistro)
        VALUES(N'Prueba eliminar','20261110',3,'PEN',NEWID(),0x01,N'{actor}');
        INSERT INTO dbo.FactoringFacturaHYT(ComprobanteId,LoteId) VALUES({factoringDeleteId},SCOPE_IDENTITY());
        """);
    var factoringDeleteData=(await commercial.ReadAsync(actor,true,factoringDeleteId,null,null,null,null,1,null,null,default)).GetProperty("Documento");
    Check(factoringDeleteData.GetProperty("MotivoEliminacion").GetString()!.Contains("factoring"),
        "La consulta informa que el lote de factoring bloquea la eliminación");
    await ExpectDomainFailure(()=>commercial.DeleteAsync(actor,true,factoringDeleteId,factoringDeleteData.GetProperty("VersionEdicion").GetString()!,default),
        "lote de factoring","Eliminar factura bloquea cualquier vínculo con factoring");
    var initialClientHelp=await commercial.ReadAsync(actor,true,null,null,null,null,"",1,null,null,default);
    Check(initialClientHelp.GetProperty("OpcionesCliente").GetArrayLength()>0,"La ayuda de ventas carga clientes activos del maestro sin filtro");
    var clientHelp=await commercial.ReadAsync(actor,true,null,null,null,null,buyerDocument,1,null,null,default);
    Check(clientHelp.GetProperty("OpcionesCliente").EnumerateArray().Any(row=>row.GetProperty("DocumentoTercero").GetString()==buyerDocument),
        "La ayuda de ventas encuentra clientes del maestro por documento");
    var customerOrderId = Convert.ToInt64(await Scalar(connection, $"""
        INSERT INTO dbo.OrdenCompraCliente(NumeroRegistroInterno,NumeroOCCliente,PresupuestoId,RevisionId,
            FechaEmisionOC,FechaRecepcionOC,UsuarioRegistro)
        VALUES(N'OC-INTERNA-QA',N'OC-VENTA-QA',{commercialBudget.BudgetId},{commercialBudget.RevisionId},
            '20261110','20261110',N'{actor}');
        DECLARE @Orden BIGINT=SCOPE_IDENTITY();
        INSERT INTO dbo.GuiaConformidad(PresupuestoId,FechaActa,NumeroActa,UsuarioRegistro)
        VALUES({commercialBudget.BudgetId},'20261110',N'GUIA-VENTA-QA',N'{actor}');
        INSERT INTO dbo.ConfirmacionFacturacion(OrdenCompraId,FechaConfirmacion,NumeroConfirmacion,UsuarioRegistro)
        VALUES(@Orden,'20261110',N'CONF-VENTA-QA',N'{actor}');
        SELECT @Orden;
        """));
    var orderOptions = (await commercial.ReadAsync(actor,true,null,null,null,null,"CONF-VENTA-QA",1,1,null,default,
        orderLookup:true)).GetProperty("OpcionesOrdenCompra");
    var otherOrders = (await commercial.ReadAsync(actor,true,null,null,null,null,"OC-VENTA-QA",1,2,null,default,
        orderLookup:true)).GetProperty("OpcionesOrdenCompra");
    Check(orderOptions.EnumerateArray().Single().GetProperty("OrdenCompraId").GetInt64()==customerOrderId &&
        otherOrders.GetArrayLength()==0, "La ayuda de órdenes permite buscar por confirmación y limita los resultados al cliente");
    foreach (var reference in new[] { "GUIA-VENTA", "OC-VENTA", "Presupuesto vinculado" })
    {
        var matches = (await commercial.ReadAsync(actor,true,null,null,null,null,reference,1,1,null,default))
            .GetProperty("OpcionesPresupuesto");
        var otherClientMatches = (await commercial.ReadAsync(actor,true,null,null,null,null,reference,1,2,null,default))
            .GetProperty("OpcionesPresupuesto");
        var match = matches.EnumerateArray().Single();
        Check(match.GetProperty("PresupuestoId").GetInt64() == commercialBudget.BudgetId &&
            match.GetProperty("NumeroGuia").GetString() == "GUIA-VENTA-QA" &&
            match.GetProperty("NumeroOCCliente").GetString() == "OC-VENTA-QA" &&
            otherClientMatches.GetArrayLength() == 0,
            "La ayuda de presupuestos encuentra " + reference + " solo para el cliente seleccionado");
    }
    await Execute(connection, $"UPDATE dbo.OrdenCompraCliente SET Estado=N'TRABAJO_COMPLETADO' WHERE OrdenCompraId={customerOrderId}");
    await Execute(connection, $"""
        INSERT INTO dbo.ReferenciaComprobanteExterno(OrdenCompraId,ConfirmacionId,FechaDocumento,CodigoTipoDocumento,Serie,NumeroDocumento,UsuarioRegistro)
        SELECT confirmacion.OrdenCompraId,confirmacion.ConfirmacionId,'20261110',N'01',N'F001',N'999',N'{actor}'
        FROM dbo.ConfirmacionFacturacion AS confirmacion WHERE confirmacion.OrdenCompraId={customerOrderId};
        """);
    var externallyBilled = await commercial.ReadAsync(actor,true,null,null,null,null,null,1,1,commercialBudget.BudgetId,default);
    Check(externallyBilled.GetProperty("OpcionesPresupuesto").GetArrayLength() == 0,
        "La ayuda excluye la OC con marca externa vigente incluso al solicitar el presupuesto por ID");
    await Execute(connection, $"UPDATE dbo.ReferenciaComprobanteExterno SET Vigente=0 WHERE OrdenCompraId={customerOrderId}");
    var eligibleAgain = await commercial.ReadAsync(actor,true,null,null,null,null,null,1,1,commercialBudget.BudgetId,default);
    Check(eligibleAgain.GetProperty("OpcionesPresupuesto").GetArrayLength() == 1,
        "La marca externa retirada permite volver a elegir el presupuesto");
    await Execute(connection,$"UPDATE dbo.ConfirmacionFacturacion SET Vigente=0 WHERE OrdenCompraId={customerOrderId}");
    await ExpectDomainFailure(()=>commercial.SaveAsync(actor,true,salesDocument with { OrdenCompraId=customerOrderId },null,default),
        "confirmación del cliente","Emisión bloquea venta asociada a OC sin confirmar");
    await ExpectDomainFailure(()=>commercial.SaveAsync(actor,true,salesDocument with { OrdenCompraId=null, Presupuestos=[commercialBudget.BudgetId] },null,default),
        "confirmación del cliente","Emisión también comprueba la OC de un presupuesto vinculado");
    await Execute(connection,$"UPDATE dbo.ConfirmacionFacturacion SET Vigente=1 WHERE OrdenCompraId={customerOrderId}");
    var salesId=await commercial.SaveAsync(actor,true,salesDocument with { OrdenCompraId=customerOrderId },null,default);
    var billed = await commercial.ReadAsync(actor,true,null,null,null,null,"OC-VENTA-QA",1,1,null,default);
    Check(billed.GetProperty("OpcionesPresupuesto").GetArrayLength() == 0,
        "La ayuda excluye el presupuesto cuando ya tiene una factura numerada vinculada");
    var salesOrderRows = (await commercial.ReadAsync(actor,true,null,new(2026,11,1),new(2026,11,30),
        null,null,1,null,null,default)).GetProperty("Filas");
    Check(salesOrderRows.EnumerateArray().Single(row => row.GetProperty("ComprobanteId").GetInt64()==salesId)
        .GetProperty("NumeroConfirmacion").GetString()=="CONF-VENTA-QA",
        "El listado muestra la confirmación vigente de la orden vinculada al guardar");
    var invoiceOptions = (await commercial.ReadAsync(actor,true,null,new(2026,11,1),new(2026,11,30),"01","F001-200",
        1,1,null,default,invoiceLookup:true)).GetProperty("FacturasNotaCredito");
    var otherInvoiceOptions = (await commercial.ReadAsync(actor,true,null,new(2026,11,1),new(2026,11,30),"01","F001-200",
        1,2,null,default,invoiceLookup:true)).GetProperty("FacturasNotaCredito");
    var olderInvoiceOptions = (await commercial.ReadAsync(actor,true,null,new(2026,10,1),new(2026,10,31),"01","F001-200",
        1,1,null,default,invoiceLookup:true)).GetProperty("FacturasNotaCredito");
    Check(invoiceOptions.EnumerateArray().Single().GetProperty("Referencia").GetString()=="F001-200" &&
        otherInvoiceOptions.GetArrayLength()==0 && olderInvoiceOptions.GetArrayLength()==0,
        "La ayuda de notas de crédito filtra facturas por cliente, fecha y número");
    var manualCredit = salesDocument with { Tipo="07", Numero="NC-QA", ReferenciaNota="F001-200",
        CodigoMotivoNota="07", Presupuestos=[] };
    var saleBeforeEdit = (await commercial.ReadAsync(actor,true,salesId,null,null,null,null,1,null,null,default)).GetProperty("Documento");
    var editVersion = saleBeforeEdit.GetProperty("VersionEdicion").GetString();
    var saleEdition = salesDocument with { OrdenCompraId=customerOrderId, VersionEdicion=editVersion,
        FechaVencimiento=new DateOnly(2026,12,15), Detalle=salesDocument.Detalle.Select(line=>line with { Descripcion="Partida comercial editada" }).ToArray() };
    Check(await commercial.SaveAsync(actor,true,saleEdition,salesId,default)==salesId,
        "La edición de venta actualiza el mismo comprobante");
    var saleEdited = (await commercial.ReadAsync(actor,true,salesId,null,null,null,null,1,null,null,default)).GetProperty("Documento");
    Check(saleEdited.GetProperty("FechaVencimiento").GetString()=="2026-12-15" &&
        saleEdited.GetProperty("Detalle")[0].GetProperty("Descripcion").GetString()=="Partida comercial editada" &&
        saleEdited.GetProperty("Presupuestos").GetArrayLength()==2 && saleEdited.GetProperty("OrdenCompraId").GetInt64()==customerOrderId,
        "Editar guarda vencimiento, detalle y vínculos de la venta");
    await ExpectDomainFailure(()=>commercial.SaveAsync(actor,true,saleEdition,salesId,default),"El comprobante cambió",
        "Una versión obsoleta no puede sobrescribir la edición de un comprobante");
    Check(await OrderCommercialState(customerOrderId)=="FACTURADO","Un comprobante emitido acredita Facturado en la OC");
    var activeReference = await Scalar(connection, $"SELECT ReferenciaId FROM dbo.ReferenciaComprobanteExterno WHERE OrdenCompraId={customerOrderId} AND ComprobanteId={salesId} AND Vigente=1");
    Check(activeReference is long, "Emisión registra la factura vinculada en la referencia vigente de la OC");
    var issuedReference = (await invoiceRepository.GetAsync(actor,customerOrderId,1,default))!.Value;
    Check(issuedReference.GetProperty("Referencia").GetProperty("ComprobanteId").GetInt64()==salesId,
        "El diálogo consulta el comprobante emitido desde la tabla de referencias");
    var issuedOrderVersion = Convert.FromBase64String(issuedReference.GetProperty("VersionFila").GetString()!);
    await ExpectDomainFailure(()=>invoiceRepository.SaveAsync(actor,new(customerOrderId,issuedOrderVersion,Guid.NewGuid(),
        new DateOnly(2026,11,10),"01","F001","MANUAL",null,null,false,null),default),
        "Emisión de comprobantes","La OC con una factura emitida rechaza el marcado manual");
    var partialCredit = manualCredit with { Numero="NC-QA-PARCIAL", Importe=10m,
        Detalle=[new(null,"Crédito parcial","UND",1,10m,10m)] };
    var partialCreditId = await commercial.SaveAsync(actor,true,partialCredit,null,default);
    Check(Equals(activeReference,await Scalar(connection,$"SELECT ReferenciaId FROM dbo.ReferenciaComprobanteExterno WHERE OrdenCompraId={customerOrderId} AND Vigente=1")),
        "La nota de crédito parcial mantiene la misma referencia activa");
    await Execute(connection,$"DELETE FROM dbo.ComprobanteHYT WHERE ComprobanteId={partialCreditId}");
    var manualCreditId = await commercial.SaveAsync(actor,true,manualCredit,null,default);
    Check(Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.ReferenciaComprobanteExterno WHERE ReferenciaId={activeReference}"))==0 &&
        Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.ReferenciaComprobanteHistorial WHERE ReferenciaId={activeReference} AND ComprobanteId={salesId}"))==1,
        "La nota de crédito total elimina la referencia operativa y conserva el comprobante en historial");
    var archivedReference = (await invoiceRepository.GetAsync(actor,customerOrderId,1,default))!.Value;
    Check(archivedReference.GetProperty("Referencia").ValueKind==JsonValueKind.Null &&
        archivedReference.GetProperty("Historial").EnumerateArray().Any(item=>
            item.GetProperty("ReferenciaId").GetInt64()==(long)activeReference! && !item.GetProperty("Vigente").GetBoolean()),
        "El diálogo muestra en el historial la referencia anulada sin tratarla como vigente");
    var orderAfterCredit = await commercial.ReadAsync(actor,true,null,null,null,null,"OC-VENTA-QA",1,1,null,default);
    Check(orderAfterCredit.GetProperty("OpcionesPresupuesto").GetArrayLength()==1,
        "La OC vuelve a estar pendiente en la ayuda después de una nota de crédito total");
    var replacementId = await commercial.SaveAsync(actor,true,salesDocument with { Numero="200-REEMPLAZO",
        OrdenCompraId=customerOrderId, Presupuestos=[commercialBudget.BudgetId] },null,default);
    var replacementReference = await Scalar(connection,$"SELECT ReferenciaId FROM dbo.ReferenciaComprobanteExterno WHERE OrdenCompraId={customerOrderId} AND ComprobanteId={replacementId}");
    Check(replacementReference is long,"Una factura asociada directamente a la OC también genera la referencia");
    var replacementData=(await commercial.ReadAsync(actor,true,replacementId,null,null,null,null,1,null,null,default)).GetProperty("Documento");
    var replacementVersion=replacementData.GetProperty("VersionEdicion").GetString()!;
    await commercial.DeleteAsync(actor,true,replacementId,replacementVersion,default);
    Check(Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.ComprobanteHYTPresupuesto WHERE ComprobanteId={replacementId}"))==0 &&
        Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.Presupuesto WHERE PresupuestoId={commercialBudget.BudgetId}"))==1,
        "Eliminar la venta retira su vínculo con el presupuesto y conserva el presupuesto");
    await commercial.DeleteAsync(actor,true,replacementId,replacementVersion,default);
    Check(Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.ReferenciaComprobanteExterno WHERE ReferenciaId={replacementReference}"))==0 &&
        Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.ReferenciaComprobanteHistorial WHERE ReferenciaId={replacementReference} AND ComprobanteId={replacementId}"))==1,
        "Eliminar la factura traslada su referencia automática al historial");
    await Execute(connection,$"DELETE FROM dbo.ComprobanteHYT WHERE ComprobanteId={manualCreditId}");
    Check(Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.ReferenciaComprobanteExterno WHERE OrdenCompraId={customerOrderId} AND ComprobanteId={salesId} AND Vigente=1"))==1,
        "Al eliminar la nota de crédito se restaura la referencia de la factura vigente");
    manualCreditId = await commercial.SaveAsync(actor,true,manualCredit,null,default);
    var savedCredit = (await commercial.ReadAsync(actor,true,manualCreditId,null,null,null,null,1,null,null,default)).GetProperty("Documento");
    Check(savedCredit.GetProperty("CodigoMotivoNota").GetString()=="07" &&
        savedCredit.GetProperty("MotivoNota").GetString()=="Devolución por ítem",
        "La nota de crédito guarda el código y la descripción SUNAT del catálogo");
    await ExpectDomainFailure(()=>commercial.SaveAsync(actor,true,manualCredit with { Numero="NC-QA-INVALIDA", ReferenciaNota="F001-000" },null,default),
        "factura emitida", "La nota de crédito rechaza una referencia ajena al cliente");
    var saleWithholding=await commercial.ReadAsync(actor,true,salesId,null,null,null,null,1,null,null,default);
    Check(saleWithholding.GetProperty("Documento").GetProperty("CodigoDetraccion").GetString()=="022" &&
        saleWithholding.GetProperty("Documento").GetProperty("ImporteDetraccion").GetDecimal()==14.16m,
        "Una factura manual sin código de material aplicable puede usar el código elegido del catálogo");
    await Execute(connection, """
        INSERT INTO dbo.ServicioMaterial(CodigoInterno,CodigoMaterialSAP,Descripcion,UnidadMedidaId,UsuarioRegistro,CodigoDetraccion)
        VALUES (N'DET-QA-LOW',NULL,N'Transporte de prueba',1,N'sql-test-editor',N'025'),
               (N'DET-QA-HIGH',N'DET-QA-SAP',N'Servicio de prueba',1,N'sql-test-editor',N'022');
        """);
    var lookupWithholding = (await commercial.ReadAsync(actor, true, null, null, null, null, null, 1, null, null, default,
        materialCodes: ["DET-QA-LOW", "DET-QA-SAP"])).GetProperty("DetraccionMaterial");
    Check(lookupWithholding.GetProperty("Porcentaje").GetDecimal() == 12m,
        "La ayuda de ventas toma el mayor porcentaje de los códigos internos y SAP");
    var mixedInvoice = salesDocument with { Numero="DET-059", Importe=1180m, CodigoDetraccion="025", Presupuestos=[],
        Detalle=[new("DET-QA-LOW","Transporte","NIU",1,600,600), new("DET-QA-SAP","Servicio","NIU",1,400,400)] };
    await commercial.SaveAsync(actor,true,mixedInvoice,null,default);
    var mixedRow = (await commercial.ReadAsync(actor,true,null,new(2026,11,1),new(2026,11,30),null,"DET-059",1,null,null,default))
        .GetProperty("Filas").EnumerateArray().Single();
    Check(mixedRow.GetProperty("Importe").GetDecimal() == 1180m &&
        mixedRow.GetProperty("PorcentajeDetraccion").GetDecimal() == 12m &&
        mixedRow.GetProperty("DetraccionDocumento").GetDecimal() == 141.60m,
        "La factura manual guarda el mayor porcentaje sobre el total con IGV");
    var importedDetraction = await commercial.SaveAsync(actor,true,mixedInvoice with { Numero="DET-XML",
        RucHYT=companyRuc, XmlOriginal="<Invoice/>", CodigoDetraccion="025", PorcentajeDetraccion=4m,
        ImporteDetraccion=47m, DetraccionDocumento=47m },null,default);
    await commercial.LinkOrderAsync(actor,importedDetraction,customerOrderId,default);
    var importedDetractionRow = (await commercial.ReadAsync(actor,true,importedDetraction,null,null,null,null,1,null,null,default)).GetProperty("Documento");
    Check(importedDetractionRow.GetProperty("PorcentajeDetraccion").GetDecimal() == 4m &&
        importedDetractionRow.GetProperty("DetraccionDocumento").GetDecimal() == 47m &&
        importedDetractionRow.GetProperty("NumeroOCCliente").GetString() == "OC-VENTA-QA",
        "Una factura importada conserva el porcentaje y el importe declarados en XML");
    Check(Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.ComprobanteHYTPresupuesto WHERE ComprobanteId={salesId}"))==2,
        "Un comprobante de venta se vincula a varios presupuestos");
    Check((await sapBudgets.GetAsync(actor,commercialBudget.BudgetId,null,1,default))!.Text("EstadoComercial")=="FACTURADA",
        "Comprobante de venta vigente asociado cambia el estado a Facturada");
    Check((await sapBudgets.GetAsync(actor,commercialBudget.BudgetId,null,1,default))!.Text("FacturadoComprobante").Equals("true",StringComparison.OrdinalIgnoreCase),
        "El presupuesto figura facturado al asociar una venta numerada");
    var newCustomer = salesDocument with { DocumentoTercero="20655555552", NombreTercero="Cliente nuevo de lote",
        Numero="700", RucHYT=companyRuc, XmlOriginal="<Invoice/>", Presupuestos=[] };
    await ExpectDomainFailure(() => commercial.ImportBatchAsync(actor,true,
        [("nuevo.xml",newCustomer),("duplicado.xml",salesDocument with { RucHYT=companyRuc, XmlOriginal="<Invoice/>" })],default),
        "duplicado.xml","El lote de ventas identifica el archivo duplicado");
    Check(Convert.ToInt32(await Scalar(connection,"SELECT COUNT(1) FROM dbo.Cliente WHERE NumeroIdentificacion=N'20655555552'"))==0,
        "Un duplicado revierte también el alta automática del cliente");
    var lastClientNumber = Convert.ToInt64(await Scalar(connection,"SELECT last_used_value FROM sys.sequences WHERE name=N'SecuenciaCodigoCliente'"));
    await commercial.ImportBatchAsync(actor,true,[("nuevo.xml",newCustomer),("segundo.xml",newCustomer with { Numero="701" })],default);
    Check(Convert.ToString(await Scalar(connection,"SELECT Codigo FROM dbo.Cliente WHERE NumeroIdentificacion=N'20655555552'"))==$"CLI-{lastClientNumber+1:D6}",
        "El alta de cliente desde comprobantes continúa la serie del maestro");
    Check(Convert.ToInt32(await Scalar(connection,"SELECT COUNT(1) FROM dbo.ComprobanteHYT WHERE EsVenta=1 AND DocumentoTercero=N'20655555552'"))==2 &&
        Convert.ToInt32(await Scalar(connection,"SELECT COUNT(1) FROM dbo.Cliente WHERE NumeroIdentificacion=N'20655555552'"))==1,
        "El lote válido registra los dos documentos y reutiliza el cliente nuevo");
    await ExpectDomainFailure(() => commercial.ImportBatchAsync(actor,false,
        [("proveedor.xml",Purchase("800","20655555553") with { RucHYT=companyRuc, XmlOriginal="<Invoice/>" }),
         ("duplicado.xml",Purchase("100") with { RucHYT=companyRuc, XmlOriginal="<Invoice/>" })],default),
        "duplicado.xml","El lote de compras identifica el archivo duplicado");
    Check(Convert.ToInt32(await Scalar(connection,"SELECT COUNT(1) FROM dbo.ProveedorHYT WHERE Ruc='20655555553'"))==0,
        "Un duplicado revierte también el alta automática del proveedor");
    var firstFactoringInvoice = await commercial.SaveAsync(actor,true,salesDocument with {Numero="9500",Presupuestos=[]},null,default);
    var secondFactoringInvoice = await commercial.SaveAsync(actor,true,salesDocument with {Numero="9501",Presupuestos=[]},null,default);
    var factoringDate = new DateOnly(2026,11,10);
    var emptyCollections = await commercial.ReadCollectionsAsync(actor, new(Search:"sin coincidencia de cobranza QA"), default);
    Check(emptyCollections.GetProperty("Total").GetInt64()==0 && emptyCollections.GetProperty("Facturas").GetArrayLength()==0,
        "Cobranza conserva el listado vacio cuando no hay facturas");
    var direct = new GestionServicios.Application.Billing.CollectionOperation(Guid.NewGuid(), factoringDate,
        "TRANSFERENCIA", "COB-01", [new(firstFactoringInvoice, 10m)]);
    var directId = await commercial.SaveCollectionAsync(actor, direct, default);
    Check(await commercial.SaveCollectionAsync(actor, direct, default) == directId,
        "Cobranza reintenta el mismo cobro sin duplicarlo");
    var partiallyCollected = (await commercial.ReadCollectionsAsync(actor, new(), default, invoiceId: firstFactoringInvoice));
    var firstBalance = partiallyCollected.GetProperty("Facturas")[0].GetProperty("Saldo").GetDecimal();
    Check(firstBalance > 0 && partiallyCollected.GetProperty("Facturas")[0].GetProperty("CobradoDirecto").GetDecimal() == 10m &&
        partiallyCollected.GetProperty("Movimientos").GetArrayLength() == 1,
        "Cobranza mantiene pendiente la factura abonada y registra su medio");
    await ExpectDomainFailure(() => commercial.SaveCollectionAsync(actor,
        direct with { OperationId = Guid.NewGuid() }, default), "ya se registró", "Cobranza rechaza un numero de operacion repetido");
    var batchFirst = await commercial.SaveAsync(actor,true,salesDocument with {Numero="COB-M1",Presupuestos=[]},null,default);
    var batchSecond = await commercial.SaveAsync(actor,true,salesDocument with {Numero="COB-M2",Presupuestos=[]},null,default);
    var batchBalance = (await commercial.ReadCollectionsAsync(actor, new(), default, invoiceId: batchFirst))
        .GetProperty("Facturas")[0].GetProperty("Saldo").GetDecimal();
    var batch = new GestionServicios.Application.Billing.CollectionOperation(Guid.NewGuid(), factoringDate,
        "DEPOSITO", "COB-LOTE", [new(batchFirst,batchBalance), new(batchSecond,batchBalance+1)]);
    await ExpectDomainFailure(() => commercial.SaveCollectionAsync(actor,batch,default), "saldos", "Cobranza rechaza todo el lote si una factura excede el saldo");
    Check((await commercial.ReadCollectionsAsync(actor,new(),default,invoiceId:batchFirst)).GetProperty("Movimientos").GetArrayLength() == 0,
        "El lote rechazado no aplica cobros parciales");
    var batchId = await commercial.SaveCollectionAsync(actor,batch with { Invoices = [new(batchFirst,batchBalance),new(batchSecond,batchBalance)] },default);
    var receipt = (await commercial.ReadCollectionsAsync(actor,new(),default,operationId:batchId)).GetProperty("Operacion");
    Check(receipt.GetProperty("Aplicaciones").GetArrayLength()==2 && receipt.GetProperty("Medio").GetString()=="DEPOSITO",
        "Cobranza recupera todas las facturas de la operacion masiva");
    var closedBatch = (await commercial.ReadCollectionsAsync(actor,new(Status:"CANCELADA",Method:"DEPOSITO"),default,selection:[batchFirst,batchSecond]))
        .GetProperty("Facturas");
    Check(closedBatch.GetArrayLength() == 2 && closedBatch.EnumerateArray().All(row => row.GetProperty("Saldo").GetDecimal()==0m),
        "Cobranza cancela ambas facturas de la operacion masiva y las filtra por medio");
    var factoring = new GestionServicios.Application.Billing.FactoringLot("Financiera de prueba",factoringDate,factoringDate.AddDays(1),
        3.125m,"REF-001",null,Guid.NewGuid(),[firstFactoringInvoice,secondFactoringInvoice]);
    var factoringId = await commercial.SaveFactoringAsync(actor,factoring,default);
    Check(await commercial.SaveFactoringAsync(actor,factoring,default)==factoringId,"Reintentar el registro de factoring conserva un solo lote");
    var factoringDetail=await commercial.ReadFactoringAsync(actor,factoringId,null,null,null,1,false,default);
    Check(factoringDetail.GetProperty("Lote").GetProperty("Facturas").GetArrayLength()==2,"El reporte de factoring recupera todas las facturas del lote");
    var withoutFactoring=await commercial.ReadAsync(actor,true,null,factoringDate.AddDays(-30),factoringDate,null,null,1,null,null,default,true);
    Check(withoutFactoring.GetProperty("Filas").EnumerateArray().All(row=>row.GetProperty("ComprobanteId").GetInt64()!=firstFactoringInvoice && row.GetProperty("ComprobanteId").GetInt64()!=secondFactoringInvoice),
        "El filtro Sin factoring excluye ambas facturas negociadas");
    var linkedSales = (await commercial.ReadAsync(actor, true, null, factoringDate.AddDays(-30), factoringDate,
        "01", null, 1, null, null, default, hasFactoring: true)).GetProperty("Filas").EnumerateArray().ToArray();
    var selectedLotSales = linkedSales.Where(row => row.GetProperty("LoteId").GetInt64() == factoringId).ToArray();
    Check(selectedLotSales.Select(row => row.GetProperty("ComprobanteId").GetInt64()).Order()
        .SequenceEqual(new[] { firstFactoringInvoice, secondFactoringInvoice }.Order()) &&
        selectedLotSales.All(row => row.GetProperty("FactoringFechaDesembolso").GetString() == "2026-11-11"),
        "El filtro Factoring Sí devuelve las dos ventas vinculadas con el lote y su fecha de desembolso");
    var unlinkedSales = (await commercial.ReadAsync(actor, true, null, factoringDate.AddDays(-30), factoringDate,
        null, null, 1, null, null, default, hasFactoring: false)).GetProperty("Filas").EnumerateArray().ToArray();
    Check(unlinkedSales.Length > 0 && unlinkedSales.All(row => !row.TryGetProperty("LoteId", out _)),
        "El filtro Factoring No devuelve ventas sin lote");
    await ExpectDomainFailure(()=>commercial.SaveFactoringAsync(actor,factoring with {OperacionId=Guid.NewGuid()},default),
        "otro lote","Una factura solo puede pertenecer a un lote de factoring");
    await ExpectDomainFailure(()=>commercial.SaveFactoringAsync(actor,factoring with {OperacionId=Guid.NewGuid(),Facturas=[purchaseId]},default),
        "facturas emitidas","No se permite incorporar provisiones de compra a factoring");
    await ExpectDomainFailure(() => commercial.SaveCollectionAsync(actor,
        direct with { OperationId=Guid.NewGuid(), Reference="COB-EN-FACTORING" }, default), "sin factoring",
        "Cobranza impide el doble cobro de una factura con factoring en proceso");
    await commercial.ChangeFactoringStatusAsync(actor,factoringId,"ACEPTADO",default);
    await commercial.ChangeFactoringStatusAsync(actor,factoringId,"CERRADO",default,deposited: 125m, depositedOn: factoringDate.AddDays(1));
    var mixed = await commercial.ReadCollectionsAsync(actor, new(Status:"CANCELADA",Method:"FACTORING"), default, invoiceId:firstFactoringInvoice);
    Check(mixed.GetProperty("Facturas")[0].GetProperty("Medio").GetString()=="MIXTO" &&
        mixed.GetProperty("Facturas")[0].GetProperty("AplicadoFactoring").GetDecimal()==firstBalance &&
        mixed.GetProperty("Factoring").GetProperty("ImporteDesembolsado").GetDecimal()==125m,
        "Cobranza distingue abono directo, saldo aplicado por factoring y deposito neto del lote");
    var draftDocument=salesDocument with {Serie=null,Numero=null,Presupuestos=[],OperacionId=Guid.NewGuid(),OrdenCompraId=customerOrderId};
    var draftId=await commercial.SaveAsync(actor,true,draftDocument,null,default);
    Check(await commercial.SaveAsync(actor,true,draftDocument,null,default)==draftId,"Reintentar un borrador no duplica el comprobante");
    var wrongCompany=Purchase("201","20699999992") with { RucHYT=companyRuc=="20100000001"?"20100000002":"20100000001",XmlOriginal="<Invoice/>" };
    await ExpectDomainFailure(()=>commercial.SaveAsync(actor,false,wrongCompany,null,default),"RUC",
        "Se rechaza XML de compra con RUC receptor distinto del configurado");
    Check(Convert.ToInt32(await Scalar(connection,"SELECT COUNT(1) FROM dbo.ProveedorHYT WHERE Ruc='20699999992'"))==0,
        "El rechazo del RUC no crea un proveedor huérfano");
    var parsed=salesDocument with {Numero="300",XmlOriginal="<Invoice/>",RucHYT=companyRuc,Presupuestos=[]};
    await commercial.SaveAsync(actor,true,parsed,draftId,default);
    Check((await commercial.ReadAsync(actor,true,draftId,null,null,null,null,1,null,null,default)).GetProperty("Documento").GetProperty("Importado").GetBoolean(),
        "Un borrador de venta se completa con el XML externo");
    await ExpectDomainFailure(()=>commercial.SaveAsync(actor,true,parsed with{Numero="301"},draftId,default),
        "borrador","Un documento importado conserva sus datos originales");
    var credit=parsed with {Tipo="07",Numero="400",ReferenciaNota="F001-300",MotivoNota="Devolución",Presupuestos=[commercialBudget.BudgetId]};
    await commercial.SaveAsync(actor,true,credit,null,default);
    var filteredSales=await commercial.ReadAsync(actor,true,null,new DateOnly(2026,11,1),new DateOnly(2026,11,30),"07",null,1,null,null,default);
    Check(filteredSales.GetProperty("Filas").EnumerateArray().All(row=>row.GetProperty("Tipo").GetString()=="07"),
        "El listado de comprobantes filtra las notas de crédito");
    }
    var securityConnections = new GestionServicios.Infrastructure.SqlConnectionFactory(connection.ConnectionString);
    var security = new SqlSecurityAdministrationRepository(securityConnections);
    var access = new SqlAccessRepository(securityConnections);
    const string role = "qa-seguridad-consulta";
    const string user = "qa-seguridad-usuario";
    const string tempHash = "hash-temporal-solo-prueba";
    const string ownHash = "hash-propio-solo-prueba";
    await security.SaveRoleAsync(actor, new(role, null, "QA Consulta parcial",
        ["CLIENTES.CONSULTAR", "CLIENTES.CREAR"]), default);
    var userCommand = new SecurityUserCommand(user, null, "Ana", "Pruebas", "qa-seguridad@example.test", role, true, tempHash);
    await security.SaveUserAsync(actor, userCommand, default);
    var createdUser = await access.FindByNameAsync("QA-SEGURIDAD@EXAMPLE.TEST");
    Check(createdUser is { MustChangePassword: true } && createdUser.PasswordHash == tempHash &&
        createdUser.Permissions.Contains("CLIENTES.CREAR") && !createdUser.Permissions.Contains("CLIENTES.MODIFICAR"),
        "Alta con contraseña temporal y permisos separados por acción");
    var listedUsers = await security.UsersAsync(actor, "Ana Pruebas", true, "TEMPORAL", 1, default);
    Check(listedUsers.Total == 1 && listedUsers.Rows.Single().GetProperty("Email").GetString() == userCommand.Email,
        "Listado de usuarios busca el nombre completo y filtra contraseña pendiente");
    await ExpectDomainFailure(() => security.SaveUserAsync(actor, userCommand with { Id = "qa-seguridad-duplicado", Email = "QA-SEGURIDAD@EXAMPLE.TEST" }, default),
        "correo", "Correo duplicado se rechaza sin distinguir mayúsculas");
    await ExpectDomainFailure(() => security.RolesAsync(user, null, 1, default),
        "permiso", "Usuario temporal no consulta perfiles por SQL");
    await ExpectDomainFailure(() => security.ChangePasswordAsync(user, "sello-anterior", tempHash, ownHash, true, default),
        "Inicia sesión nuevamente", "Cambio obligatorio exige el sello vigente");
    await security.ChangePasswordAsync(user, createdUser!.SecurityStamp, tempHash, ownHash, true, default);
    var updatedUser = (await access.FindByIdAsync(user))!;
    Check(!updatedUser.MustChangePassword && updatedUser.PasswordHash == ownHash &&
        updatedUser.SecurityStamp != createdUser.SecurityStamp, "Cambio obligatorio persiste el hash y revoca la sesión temporal");
    await ExpectFailure(() => Execute(connection, "EXEC dbo.spu_MantCliente_Guardar @UsuarioId=N'qa-seguridad-usuario',@CorrelacionId=NULL,@Datos=N'{}',@Id=1;"),
        "permiso", "Permiso para crear no autoriza editar el cliente por SQL");
    await ExpectDomainFailure(() => security.AuditAsync(user, DateTimeOffset.UtcNow.AddDays(-1), DateTimeOffset.UtcNow.AddDays(1),
        null, null, null, null, 1, default), "permiso", "Auditoría restringida por SQL");
    var partialRole = (await security.RoleAsync(actor, role, default))!.Value;
    await security.SaveRoleAsync(actor, new(role, partialRole.GetProperty("ConcurrencyStamp").GetString(),
        "QA Consulta parcial", ["CLIENTES.CONSULTAR"]), default);
    var reduced = (await access.FindByIdAsync(user))!;
    Check(reduced.SecurityStamp == updatedUser.SecurityStamp && !reduced.Permissions.Contains("CLIENTES.CREAR"),
        "Retirar una acción se refleja en una sesión vigente");
    var details = (await security.UserAsync(actor, user, default))!.Value;
    await security.UserActionAsync(actor, user, details.GetProperty("ConcurrencyStamp").GetString()!,
        "RESTABLECER", tempHash, "Restablecimiento de prueba", default);
    var reset = (await access.FindByIdAsync(user))!;
    Check(reset.MustChangePassword && reset.SecurityStamp != updatedUser.SecurityStamp,
        "Restablecimiento exige cambiar la contraseña y revoca sesiones");
    await ExpectDomainFailure(() => security.UserActionAsync(actor, actor, "version-fixture-admin",
        "DESACTIVAR", null, "Prueba de protección", default), "administrador", "No se puede desactivar al último administrador");
    var adminRole = (await security.RoleAsync(actor, "HYT-ADMIN", default))!.Value;
    await ExpectDomainFailure(() => security.SaveRoleAsync(actor, new("HYT-ADMIN", adminRole.GetProperty("ConcurrencyStamp").GetString(),
        "Administrador", ["CLIENTES.CONSULTAR"]), default), "administrador", "No se pueden retirar los permisos al último administrador");
    var audit = await security.AuditAsync(actor, DateTimeOffset.UtcNow.AddDays(-1), DateTimeOffset.UtcNow.AddDays(1),
        userCommand.Email, null, "AspNetUsers", "USUARIO_RESTABLECER", 1, default);
    var auditDetail = (await security.AuditEventAsync(actor, audit.Data.Rows.Single().GetProperty("EventoId").GetInt64(), default))!.Value;
    Check(audit.Data.Total == 1 && audit.Options.Any(row => row.GetProperty("Accion").GetString() == "USUARIO_RESTABLECER") &&
        auditDetail.GetProperty("Motivo").GetString() == "Restablecimiento de prueba" &&
        !auditDetail.GetRawText().Contains(tempHash) && !auditDetail.GetRawText().Contains(ownHash),
        "Auditoría filtra por usuario y acción, conserva motivo y excluye hashes");
    var budgetAudit = await security.AuditAsync(actor, DateTimeOffset.UtcNow.AddDays(-1), DateTimeOffset.UtcNow.AddDays(1),
        null, null, "Presupuesto", "GENERAR_IMPRESION", 1, default);
    Check(budgetAudit.Data.Rows.Count > 0 &&
        budgetAudit.Data.Rows.All(row => row.GetProperty("Entidad").GetString() == "PresupuestoRevision") &&
        budgetAudit.Options.Count(row => row.GetProperty("Entidad").GetString() == "Presupuesto" &&
            row.GetProperty("Accion").GetString() == "GENERAR_IMPRESION") == 1 &&
        budgetAudit.Options.All(row => row.GetProperty("Entidad").GetString() != "PresupuestoRevision"),
        "Auditoría agrupa Presupuestos y permite filtrar eventos de revisión");
    var secondPosition = await Save(connection, Payload([Manual(price:50m)],attention:"INVITACION"));
    secondPosition = await State(connection, secondPosition, "ENVIADO");
    var secondOrderData = new { RevisionId=secondPosition.RevisionId, ocPayload.NumeroOCCliente, ocPayload.Posicion, ocPayload.FechaEmisionOC, ocPayload.FechaRecepcionOC, ocPayload.Observacion };
    await ExpectFailure(() => SaveDocument(connection,"OC",secondPosition.BudgetId,secondPosition.HeaderVersion,secondOrderData,Guid.NewGuid()),
        "ya está registrada","La misma OC no acepta una posición duplicada para el cliente");
    var secondOrderId = await SaveDocument(connection,"OC",secondPosition.BudgetId,secondPosition.HeaderVersion,secondOrderData with { Posicion="020" },Guid.NewGuid());
    Check((string?)await Scalar(connection,$"SELECT Posicion FROM dbo.OrdenCompraCliente WHERE OrdenCompraId={secondOrderId}")=="020",
        "La misma OC admite otra posición y conserva el cero inicial");
    await Execute(connection,$"UPDATE dbo.OrdenCompraCliente SET Importe=9999 WHERE OrdenCompraId={secondOrderId};");
    var expectedOrderSubtotal=(decimal)(await Scalar(connection,$"SELECT Subtotal FROM dbo.PresupuestoRevision WHERE RevisionId={secondPosition.RevisionId}"))!;
    Check(expectedOrderSubtotal != (decimal)(await Scalar(connection,$"SELECT Total FROM dbo.PresupuestoRevision WHERE RevisionId={secondPosition.RevisionId}"))!,
        "El presupuesto de prueba distingue el subtotal del total con IGV");
    var ordersByNumber=await documents.ListAsync(ocKind,actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),ocPayload.NumeroOCCliente,1,null,null,CancellationToken.None);
    var secondListed=ordersByNumber.Rows.Single(row => row.GetProperty("Id").GetInt64()==secondOrderId);
    Check(ordersByNumber.Total==2 && secondListed.GetProperty("Posicion").GetString()=="020" && secondListed.GetProperty("Importe").GetDecimal()==expectedOrderSubtotal,
        "El listado muestra ambas posiciones y usa el subtotal sin IGV del presupuesto");
    var secondReported=(await Report("OC_CLIENTE")).Rows.Single(row => row.GetProperty("Id").GetInt64()==secondOrderId);
    Check(secondReported.GetProperty("PosicionOC").GetString()=="020" && secondReported.GetProperty("Total").GetDecimal()==expectedOrderSubtotal,
        "Consultas y reportes muestra la posición y usa el subtotal sin IGV del presupuesto");
    object DatedBudget(string type, string date) => new
    {
        ClienteId=1,TiendaId=1,TipoAtencion=type,Descripcion="Trabajo con fecha de ejecución",
        Revision=new { FechaEmision="2026-11-03",CodigoMoneda="PEN",CodigoTipoIGV="SIN_IGV",FechaEjecucion=date },
        Partidas=new[] { Manual() }
    };
    async Task<GestionServicios.Application.Budgets.BudgetVersion> CreateForCorrection(string type) =>
        await repository.SaveAsync(actor,JsonSerializer.Serialize(DatedBudget(type,"2026-11-02")),null,false,default);
    async Task<GestionServicios.Application.Budgets.BudgetVersion> CurrentVersion(long id)
    {
        var result=(await repository.GetAsync(actor,id,null,1,default))!;
        return new(id,result.Revision.GetProperty("RevisionId").GetInt64(),result.Text("NumeroInterno"),1,
            Convert.FromBase64String(result.Text("VersionFila")), Convert.FromBase64String(result.Revision.GetProperty("VersionFila").GetString()!));
    }
    var registered=await CreateForCorrection("EMERGENCIA");
    var preview=(await repository.GetAsync(actor,registered.BudgetId,null,1,default))!;
    var destination=preview.Text("NumeroDestino");
    Check(preview.Data.GetProperty("LiberaNumero").GetBoolean() && preview.Data.GetProperty("PuedeEliminar").GetBoolean()
        && destination.StartsWith("PPTO "), "Emergencia registrada y ejecutada automáticamente admite ambas correcciones");
    await ExpectDomainFailure(()=>repository.CorrectAsync("sql-test-budget-only",registered,"ELIMINAR","Duplicado",true,null,null,default),
        "permiso","El permiso de consulta no autoriza eliminar");
    await ExpectDomainFailure(()=>repository.CorrectAsync(actor,registered,"ELIMINAR"," ",true,null,null,default),
        "motivo","SQL exige el motivo de la eliminación");
    await repository.CorrectAsync(actor,registered,"CAMBIAR_TIPO","Digitación incorrecta",true,destination,null,default);
    var invitationVersion=await CurrentVersion(registered.BudgetId);
    var invitationRecord=(await repository.GetAsync(actor,registered.BudgetId,null,1,default))!;
    Check(invitationVersion.Number==destination && invitationVersion.RevisionId==registered.RevisionId &&
        invitationRecord.Text("TipoAtencion")=="INVITACION" && invitationRecord.Text("NumeroDestino")==registered.Number &&
        invitationRecord.Revision.GetProperty("FechaEjecucion").ValueKind==JsonValueKind.Null &&
        invitationRecord.Revision.GetProperty("Subtotal").GetDecimal()==preview.Revision.GetProperty("Subtotal").GetDecimal() &&
        Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.Ejecucion WHERE PresupuestoId={registered.BudgetId}"))==0,
        "Pasar a invitación libera el último PS y conserva la revisión y el subtotal sin ejecución");
    await ExpectDomainFailure(()=>repository.CorrectAsync(actor,registered,"ELIMINAR","Duplicado",true,null,null,default),
        "cambió","La versión previa al cambio ya no permite eliminar");
    await ExpectDomainFailure(()=>repository.CorrectAsync(actor,invitationVersion,"CAMBIAR_TIPO","Error",true,registered.Number,null,default),
        "fecha","La emergencia requiere fecha");
    await repository.CorrectAsync(actor,invitationVersion,"CAMBIAR_TIPO","Reclasificación",true,registered.Number,new(2026,11,7),default);
    Check(Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.Ejecucion WHERE PresupuestoId={registered.BudgetId} AND Estado=N'TERMINADA' AND FechaTerminoReal='20261107'"))==1,
        "Volver a emergencia genera una única ejecución terminada con la fecha indicada");
    var previousVersion=await CurrentVersion(registered.BudgetId);
    var laterBudget=await CreateForCorrection("EMERGENCIA");
    await ExpectDomainFailure(()=>repository.CorrectAsync(actor,previousVersion,"ELIMINAR","Duplicado",true,null,null,default),
        "correlativo","El alta concurrente obliga a revisar la liberación del número");
    await repository.CorrectAsync(actor,previousVersion,"ELIMINAR","Duplicado intermedio",false,null,null,default);
    Check(await repository.GetAsync(actor,registered.BudgetId,null,1,default) is null &&
        (await repository.ListAsync(actor,DateTimeOffset.UtcNow.AddDays(-1),DateTimeOffset.UtcNow.AddDays(1),registered.Number,1,null,default)).Total==0 &&
        Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(1) FROM dbo.EventoAuditoria WHERE Entidad=N'Presupuesto' AND RegistroId=N'{registered.BudgetId}' AND Accion=N'ELIMINAR' AND Motivo=N'Duplicado intermedio'"))==1,
        "La baja intermedia deja auditoría y desaparece del listado y consulta");
    await repository.CorrectAsync(actor,laterBudget,"ELIMINAR","Duplicado final",true,null,null,default);
    var reusedBudget=await CreateForCorrection("EMERGENCIA");
    Check(reusedBudget.Number==laterBudget.Number && reusedBudget.BudgetId!=laterBudget.BudgetId && reusedBudget.Number!=registered.Number,
        "Se reutiliza solo el último correlativo, sin rellenar el hueco anterior ni reciclar identificadores");
    await SaveDocument(connection,"GUIA",reusedBudget.BudgetId,reusedBudget.HeaderVersion,
        new {FechaActa="2026-11-03",NumeroActa="GUIA-CORRECCION"}, Guid.NewGuid());
    var withGuide=await CurrentVersion(reusedBudget.BudgetId);
    var sentVersion=await CurrentVersion(fromRepository.BudgetId);
    foreach(var forbidden in new[] { withGuide,sentVersion })
    {
        foreach(var operation in new[]{"ELIMINAR","CAMBIAR_TIPO"})
            await ExpectDomainFailure(()=>repository.CorrectAsync(actor,forbidden,operation,"Corrección",true,null,null,default),
                "no admite", $"SQL bloquea {operation} con guía o envío");
    }
    var costBudget = await CreateForCorrection("INVITACION");
    var correctionSupplier = Convert.ToInt64(await Scalar(connection,"SELECT MIN(ProveedorId) FROM dbo.ProveedorHYT WHERE Activo=1"));
    await payroll.SaveCostAsync(actor,new(Guid.NewGuid(),costBudget.BudgetId,correctionSupplier,"Servicio vinculado",30m,"PEN",null),default);
    var costRecord = (await repository.GetAsync(actor,costBudget.BudgetId,null,1,default))!;
    Check(!costRecord.Data.GetProperty("PuedeEliminar").GetBoolean(), "Un costo vinculado impide ofrecer la eliminación");
    await ExpectDomainFailure(()=>repository.CorrectAsync(actor,costBudget,"ELIMINAR","Ya no corresponde",true,null,null,default),
        "no admite","SQL no da de baja un presupuesto con costos de proveedor");
    var intermediate = await CreateForCorrection("INVITACION");
    var intermediatePreview = (await repository.GetAsync(actor,intermediate.BudgetId,null,1,default))!;
    var laterInvitation = await CreateForCorrection("INVITACION");
    await repository.CorrectAsync(actor,intermediate,"CAMBIAR_TIPO","Era una emergencia",false,intermediatePreview.Text("NumeroDestino"),new(2026,11,8),default);
    var followingInvitation = await CreateForCorrection("INVITACION");
    Check(long.Parse(followingInvitation.Number.Split(' ')[1]) == long.Parse(laterInvitation.Number.Split(' ')[1])+1,
        "Cambiar de tipo un número intermedio respeta el último correlativo de la serie");
    await ExpectDomainFailure(()=>repository.CorrectAsync(actor,followingInvitation,"CAMBIAR_TIPO","Error",true,intermediatePreview.Text("NumeroDestino"),new(2026,11,8),default),
        "correlativo","La confirmación caduca si cambió la serie de destino");
    var completedEmergency=await Save(connection,DatedBudget("EMERGENCIA","2026-11-02"));
    var emergencyExecution=await Scalar(connection,$"""
        SELECT EjecucionId FROM dbo.Ejecucion
        WHERE PresupuestoId={completedEmergency.BudgetId} AND Estado=N'TERMINADA'
            AND FechaInicioReal='20261102' AND FechaTerminoReal='20261102'
        """);
    Check(emergencyExecution is long,"Guardar una emergencia crea su ejecución terminada con la fecha indicada");
    Check(Convert.ToInt32(await Scalar(connection,$"""
        SELECT COUNT(*) FROM dbo.EventoAuditoria WHERE Entidad=N'Ejecucion' AND RegistroId=N'{emergencyExecution}'
            AND Accion=N'CREAR' AND EstadoNuevo=N'TERMINADA'
        """))==1,"La ejecución automática queda auditada");
    var correctedEmergency=await Save(connection,DatedBudget("EMERGENCIA","2026-11-03"),completedEmergency);
    await Save(connection,DatedBudget("EMERGENCIA","2026-11-03"),correctedEmergency);
    Check(Convert.ToInt32(await Scalar(connection,$"""
        SELECT COUNT(*) FROM dbo.Ejecucion WHERE PresupuestoId={completedEmergency.BudgetId} AND EjecucionId={emergencyExecution}
            AND Estado=N'TERMINADA' AND FechaInicioReal='20261103' AND FechaTerminoReal='20261103'
        """))==1,"Corregir la fecha actualiza la misma ejecución terminada");
    Check(Convert.ToInt32(await Scalar(connection,$"""
        SELECT COUNT(*) FROM dbo.EventoAuditoria WHERE Entidad=N'Ejecucion' AND RegistroId=N'{emergencyExecution}'
            AND Accion=N'ACTUALIZAR'
        """))==1,"La corrección genera una sola entrada de auditoría, incluso al guardar otra vez");
    var plannedInvitation=await Save(connection,DatedBudget("INVITACION","2026-11-04"));
    Check(Convert.ToInt32(await Scalar(connection,$"SELECT COUNT(*) FROM dbo.Ejecucion WHERE PresupuestoId={plannedInvitation.BudgetId}"))==0 &&
        Convert.ToDateTime(await Scalar(connection,$"SELECT FechaEjecucion FROM dbo.PresupuestoRevision WHERE RevisionId={plannedInvitation.RevisionId}"))==new DateTime(2026,11,4),
        "La invitación conserva la fecha de referencia y deja pendiente el registro de ejecución");
    foreach (var (frequency, period, document, expectedBase, expectedPensionBasis) in new[]
    {
        ("SEMANAL", new DateOnly(2030, 4, 1), "TOTAL-SEM", 500.00m, 300.00m),
        ("QUINCENAL", new DateOnly(2030, 4, 16), "TOTAL-QUI", 1000.00m, 1200.00m),
        ("MENSUAL", new DateOnly(2030, 4, 1), "TOTAL-MES", 2000.01m, 1200.00m)
    })
    {
        var concept = frequency == "MENSUAL" ? onpPension : pension;
        var rate = concept.Regimen == "ONP" ? 13m : 10m;
        var input = new WorkerInput(null, document, "Trabajador sueldo total", "PLANILLA", new(2030, 3, 1),
            true, null, false, null, null, MonthlySalary: 1200m, UpdatePosition: true,
            PaySettings: new(null, null, concept.Regimen, concept.Regimen == "AFP" ? "Prima AFP" : null, frequency),
            TotalMonthlySalary: 2000.01m, UpdateTotalMonthlySalary: true);
        var salaryWorkerId = await workers.SaveWorkerAsync(actor, input, default);
        var salaryWorker = (await workers.WorkersAsync(actor, salaryWorkerId, null, null, 1, default)).Single();
        Check(salaryWorker is { MonthlySalary: 1200m, TotalMonthlySalary: 2000.01m },
            $"La ficha devuelve ambos sueldos para frecuencia {frequency}");

        var salaryPlan = await payroll.PlanAsync(actor, frequency, period, default);
        var salaryRow = salaryPlan.Filas.Single(row => row.TrabajadorId == salaryWorkerId);
        Check(salaryRow.Base == expectedBase && salaryRow.Descuento == 0m &&
            !(salaryRow.Ajustes ?? []).Any(item => item.ConceptoId == concept.ConceptoId) &&
            salaryPlan.Conceptos!.Any(item => item.ConceptoId == concept.ConceptoId && item.Previsional) &&
            (frequency == "QUINCENAL" ? salaryRow.SueldoMensual : salaryRow.BasePrevisional) == expectedPensionBasis,
            $"La planificación {frequency} precarga el sueldo total y ofrece {concept.Regimen} como cargo manual");
        if (frequency == "QUINCENAL")
        {
            var firstSalaryHalf = await payroll.PlanAsync(actor, frequency, period.AddDays(-15), default);
            Check(firstSalaryHalf.Filas.Single(row => row.TrabajadorId == salaryWorkerId).Base == 1000.01m,
                "La primera quincena redondea la mitad del sueldo total y la segunda completa el importe");
        }

        await payroll.SavePlanAsync(actor, frequency, period, null,
            [new()
            {
                TrabajadorId = salaryWorkerId, Base = salaryRow.Base,
                Ajustes = [new("DESCUENTO", period, null, concept.Nombre, 0, 0m, concept.ConceptoId, rate, expectedPensionBasis)]
            }], default);
        await workers.SaveWorkerAsync(actor, input with
        {
            Id = salaryWorkerId, Version = salaryWorker.Version, TotalMonthlySalary = 3000m
        }, default);
        var storedSalary = (await payroll.PlanAsync(actor, frequency, period, default)).Filas
            .Single(row => row.TrabajadorId == salaryWorkerId);
        Check(storedSalary.Base == expectedBase && storedSalary.Descuento == expectedPensionBasis * rate / 100 &&
            storedSalary.Ajustes!.Single(item => item.ConceptoId == concept.ConceptoId).BasePorcentaje == expectedPensionBasis,
            $"El plan {frequency} guardado conserva el cargo manual y la base de {concept.Regimen}");
    }
    var salaryEstimates = await payroll.PensionEstimatesAsync(actor, new(2030, 4, 1), default, includeWorkers: true);
    Check(salaryEstimates.Single(row => row.Entidad == "Prima AFP").Trabajadores!
        .Count(row => row.Documento.StartsWith("TOTAL-") && row.SueldoMensual == 1200m) == 2 &&
        salaryEstimates.Single(row => row.Entidad == "ONP").Trabajadores!
        .Any(row => row.Documento == "TOTAL-MES" && row.SueldoMensual == 1200m),
        "Pensiones conserva el sueldo base mensual para AFP y ONP aunque la ficha tenga sueldo total");

    var salaryGratuity = await payroll.PlanAsync(actor, "GRATIF", new(2030, 7, 1), default);
    var gratuityWorker = (await workers.WorkersAsync(actor, null, "TOTAL-MES", null, 1, default)).Single();
    Check(salaryGratuity.Filas.Single(row => row.TrabajadorId == gratuityWorker.Id).Base == 1200m,
        "Gratificaciones precarga el sueldo base mensual de 1200 aunque el sueldo total sea 3000");
    var salaryCts = await payroll.PlanAsync(actor, "CTS", new(2030, 5, 1), default);
    Check(salaryCts.Filas.Single(row => row.TrabajadorId == gratuityWorker.Id).Base == 600m,
        "CTS precarga la mitad del sueldo base mensual de 1200 aunque el sueldo total sea 3000");

    var uploadBudget = await Save(connection,Payload([Manual()],attention:"INVITACION"));
    uploadBudget = await State(connection,uploadBudget,"ENVIADO");
    var uploadOrder = await SaveDocument(connection,"OC",uploadBudget.BudgetId,uploadBudget.HeaderVersion,
        ocPayload with { RevisionId=uploadBudget.RevisionId,NumeroOCCliente="OC-PENDIENTE-SUBIDA" },Guid.NewGuid());
    var pendingFrom=new DateTimeOffset(2026,1,1,5,0,0,TimeSpan.Zero);
    var pendingUntil=DateTimeOffset.UtcNow.AddDays(1);
    Task<GestionServicios.Application.Followup.DocumentPage> PendingList() =>
        documents.ListAsync(ocKind,actor,pendingFrom,pendingUntil,"OC-PENDIENTE-SUBIDA",1,null,null,default,pendingUpload:true);
    Task<GestionServicios.Application.Reporting.ReportPage> PendingReport(string kind) =>
        reportingRepository.ReportAsync(actor,kind,pendingFrom,pendingUntil,1,default,filters:new(Search:"OC-PENDIENTE-SUBIDA",PendingUpload:true));

    var lookup = (await documents.GetAsync(ocKind,actor,uploadOrder,null,1,default))!;
    await documents.SaveAsync(guideKind,actor,uploadBudget.BudgetId,lookup.Data.GetProperty("VersionPadre").GetBytesFromBase64(),
        JsonSerializer.Serialize(new { FechaActa="2026-11-04",NumeroActa="GUIA-PRUEBA-SUBIDA" }),Guid.NewGuid(),null,null,default);
    Check((await PendingList()).Total==0,"La guía por sí sola no convierte una OC sin ejecutar en pendiente de subida");
    await Execute(connection,$"""
        INSERT INTO dbo.Ejecucion (PresupuestoId,FechaInicioReal,FechaTerminoReal,Estado,UsuarioRegistro)
        VALUES ({uploadBudget.BudgetId},'20261105','20261105',N'TERMINADA',N'sql-test-editor');
        UPDATE dbo.GuiaConformidad SET Estado=N'ANULADA' WHERE PresupuestoId={uploadBudget.BudgetId};
        """);
    Check((await PendingList()).Total==0 && (await PendingReport("SEGUIMIENTO_OC")).Total==0,
        "Una OC ejecutada con guía anulada no entra a los pendientes de subida");
    await Execute(connection,$"UPDATE dbo.GuiaConformidad SET Estado=N'REGISTRADA' WHERE PresupuestoId={uploadBudget.BudgetId};");
    var pendingOC=(await PendingList()).Rows.Single();
    Check(pendingOC.GetProperty("PendienteSubida").GetBoolean() && pendingOC.GetProperty("Estado").GetString()=="EJECUTADO",
        "La OC ejecutada con guía vigente conserva su estado y queda pendiente de subida");
    foreach(var kind in new[]{"OC_CLIENTE","SEGUIMIENTO_OC","CUADRO_ENVIO"})
        Check((await PendingReport(kind)).Rows.Single().GetProperty("PendienteSubida").GetBoolean(),"El filtro de subida comparte la regla en "+kind);
    await documents.MarkUploadAsync(actor,uploadedOn,[new(uploadOrder,pendingOC.GetProperty("VersionFila").GetBytesFromBase64())],default);
    Check((await PendingList()).Total==0 && (await PendingReport("SEGUIMIENTO_OC")).Total==0 && (await PendingReport("CUADRO_ENVIO")).Total==0,
        "Registrar la fecha retira la OC del listado y cuadros pendientes de subida");
    var retainedOC=(await documents.ListAsync(ocKind,actor,pendingFrom,pendingUntil,"OC-PENDIENTE-SUBIDA",1,null,null,default)).Rows.Single();
    Check(retainedOC.GetProperty("Estado").GetString()=="EJECUTADO" &&
        retainedOC.GetProperty("FechaSubidaPlataforma").GetString()=="2026-12-10",
        "El marcado no cambia el estado comercial de la OC");

    const string anotherAdmin = "qa-seguridad-admin";
    await security.SaveUserAsync(actor, userCommand with { Id = anotherAdmin, Email = "qa-admin@example.test", RoleId = "HYT-ADMIN" }, default);
    var another = (await access.FindByIdAsync(anotherAdmin))!;
    await security.ChangePasswordAsync(anotherAdmin, another.SecurityStamp, tempHash, ownHash, true, default);
    var anotherVersion = (await security.UserAsync(actor, anotherAdmin, default))!.Value.GetProperty("ConcurrencyStamp").GetString()!;
    async Task<bool> TryDeactivate(string id, string version)
    {
        try { await security.UserActionAsync(id, id, version, "DESACTIVAR", null, "Prueba concurrente", default); return true; }
        catch (GestionServicios.Application.Maintenance.MaintenanceException error) when (error.Message.Contains("administrador", StringComparison.Ordinal))
        { return false; }
    }
    var outcomes = await Task.WhenAll(TryDeactivate(actor, "version-fixture-admin"), TryDeactivate(anotherAdmin, anotherVersion));
    Check(outcomes.Count(success => success) == 1, "Dos desactivaciones concurrentes conservan un administrador activo");
    Console.WriteLine($"SQL real: {checks} comprobaciones aprobadas en base aislada.");
}
finally
{
    if (!Regex.IsMatch(testDatabase,@"^SistemaWebHYT_Test_[a-f0-9]{32}$")) throw new InvalidOperationException("Destino temporal inesperado.");
    await using var cleanup = new SqlConnection(localConnection + "Initial Catalog=master;"); await cleanup.OpenAsync();
    await Execute(cleanup,$"IF DB_ID(N'{testDatabase}') IS NOT NULL BEGIN ALTER DATABASE [{testDatabase}] SET SINGLE_USER WITH ROLLBACK IMMEDIATE; DROP DATABASE [{testDatabase}]; END;");
    Console.WriteLine("Base temporal eliminada; SistemaWebHYT de trabajo no recibió datos de prueba.");
}

sealed record BudgetVersion(long BudgetId,long RevisionId,string Number,int RevisionNumber,byte[] HeaderVersion,byte[] RevisionVersion);
