-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/12/2026
-- Description:   Limpia los datos de operación de HYT y reinicia los correlativos de los módulos vaciados.
-- =============================================
-- Ejecutar en una conexión dedicada, con la aplicación detenida y un respaldo verificado.
-- Seleccionar SistemaWebHYT y ejecutar el archivo completo. Con @Aplicar = 0 solo se muestra el alcance.
-- Los adjuntos se desvinculan en SQL. Los archivos físicos y los objetos de R2 se conservan.
SET NOCOUNT ON;
SET XACT_ABORT ON;
SET ANSI_NULLS ON;
SET ANSI_PADDING ON;
SET ANSI_WARNINGS ON;
SET ARITHABORT ON;
SET CONCAT_NULL_YIELDS_NULL ON;
SET QUOTED_IDENTIFIER ON;
SET NUMERIC_ROUNDABORT OFF;

DECLARE @Aplicar BIT = 0;

IF DB_NAME() <> N'SistemaWebHYT' OR @@TRANCOUNT <> 0
    THROW 51000, N'Selecciona SistemaWebHYT en una sesión sin transacciones abiertas.', 1;

DECLARE @Plan TABLE
(
    Tabla SYSNAME NOT NULL PRIMARY KEY,
    Accion NVARCHAR(24) NOT NULL,
    ObjetoId INT NULL,
    Eliminada BIT NOT NULL DEFAULT 0
);

INSERT INTO @Plan (Tabla, Accion)
SELECT lista.Tabla, N'Conservar'
FROM (VALUES
    (N'AspNetRoleClaims'), (N'AspNetRoles'), (N'AspNetUserClaims'), (N'AspNetUserLogins'),
    (N'AspNetUserRoles'), (N'AspNetUsers'), (N'AspNetUserTokens'), (N'Permiso'), (N'RolPermiso'),
    (N'ConfiguracionHYT'), (N'FirmaPresupuestoHYT'), (N'SerieComprobanteHYT'), (N'TelecreditoHYT'),
    (N'Zona'), (N'Especialidad'), (N'TipoServicio'), (N'UnidadMedida'), (N'ServicioMaterial'), (N'MaterialZona'),
    (N'Tarifario'), (N'TarifarioVersion'), (N'TarifarioVersionZona'), (N'TarifarioPartida'), (N'TarifarioPartidaZona'),
    (N'BancoPeruHYT'), (N'DetraccionCatalogoHYT'), (N'EntidadPrevisionalHYT'), (N'Moneda'),
    (N'MotivoNotaCreditoHYT'), (N'TasaIGV'), (N'TipoDocumento'), (N'TipoIGV'),
    (N'UbigeoDepartamentos'), (N'UbigeoDistritos'), (N'UbigeoProvincias')
) AS lista(Tabla);

INSERT INTO @Plan (Tabla, Accion)
SELECT lista.Tabla, N'Vaciar'
FROM (VALUES
    (N'ArchivoAdjunto'), (N'CargoTrabajadorHYT'), (N'CeseTrabajadorHYT'), (N'CierrePersonalHYT'),
    (N'ClienteEnlaceDocumento'), (N'CobranzaAplicacionHYT'), (N'CobranzaOperacionHYT'),
    (N'ComprobanteHYT'), (N'ComprobanteHYTCosto'), (N'ComprobanteHYTPago'), (N'ComprobanteHYTPresupuesto'),
    (N'ConceptoPlanillaHYT'), (N'ConfirmacionArchivo'), (N'ConfirmacionFacturacion'), (N'ContactoCliente'),
    (N'CostoProveedorPresupuesto'), (N'DocumentoOperacion'), (N'Ejecucion'), (N'FactoringFacturaHYT'),
    (N'FactoringLoteHYT'), (N'GuiaArchivo'), (N'GuiaConformidad'), (N'GuiaPartida'), (N'ImpresionPresupuesto'),
    (N'JornadaHYT'), (N'MovimientoPersonalHYT'), (N'ObligacionPersonalHYT'), (N'OrdenCompraArchivo'),
    (N'OrdenCompraCliente'), (N'PagoProveedorHYT'), (N'PeriodoVacacionesHYT'), (N'PlanPagoDetalleHYT'),
    (N'PlanPagoHYT'), (N'PlanPensionHYT'), (N'PolizaSctrHYT'), (N'PolizaSctrTrabajadorHYT'), (N'Presupuesto'),
    (N'PresupuestoPartida'), (N'PresupuestoRevision'), (N'ProveedorCliente'), (N'ProveedorHYT'),
    (N'ReferenciaComprobanteExterno'), (N'ReferenciaComprobanteHistorial'), (N'SeguimientoCliente'),
    (N'Tienda'), (N'TrabajadorConceptoHYT'), (N'TrabajadorHYT'), (N'VacacionesHYT')
) AS lista(Tabla);

INSERT INTO @Plan (Tabla, Accion)
VALUES (N'Cliente', N'Vaciar salvo tarifario'), (N'EventoAuditoria', N'Vaciar auditoría'),
    (N'NumeracionInterna', N'Reiniciar'), (N'PresupuestoCorrelativoSerie', N'Reiniciar'),
    (N'PresupuestoCorrelativoGlobal', N'Reiniciar'), (N'PresupuestoCorrelativoMensual', N'Reiniciar');

UPDATE tarea SET ObjetoId = OBJECT_ID(N'dbo.' + QUOTENAME(tarea.Tabla), N'U')
FROM @Plan AS tarea;

SELECT COALESCE(tarea.Accion, N'Sin clasificar') AS Accion,
    COALESCE(QUOTENAME(SCHEMA_NAME(tabla.schema_id)) + N'.' + QUOTENAME(tabla.name), N'[dbo].' + QUOTENAME(tarea.Tabla)) AS Tabla,
    CAST(CASE WHEN tabla.object_id IS NULL THEN 0 ELSE 1 END AS BIT) AS Existe,
    conteo.FilasAproximadas
FROM @Plan AS tarea
FULL JOIN (SELECT object_id, schema_id, name FROM sys.tables WHERE is_ms_shipped = 0) AS tabla
    ON tabla.object_id = tarea.ObjetoId
OUTER APPLY
(
    SELECT SUM(particion.rows) AS FilasAproximadas
    FROM sys.partitions AS particion
    WHERE particion.object_id = tabla.object_id AND particion.index_id IN (0, 1)
) AS conteo
ORDER BY Accion, Tabla;

IF EXISTS (SELECT 1 FROM @Plan AS tarea WHERE tarea.ObjetoId IS NULL)
    OR EXISTS
    (
        SELECT 1 FROM sys.tables AS tabla
        WHERE tabla.is_ms_shipped = 0
          AND NOT EXISTS (SELECT 1 FROM @Plan AS tarea WHERE tarea.ObjetoId = tabla.object_id)
    )
    THROW 51001, N'El esquema no coincide con el alcance del script. Revisa las tablas ausentes o sin clasificar.', 1;

SELECT COUNT_BIG(DISTINCT tarifa.ClienteId) AS ClientesQueSeConservanPorTarifarios
FROM dbo.Tarifario AS tarifa;

IF @Aplicar = 0
BEGIN
    PRINT N'Vista previa. Para ejecutar el reinicio cambia @Aplicar a 1.';
    RETURN;
END;

BEGIN TRY
    BEGIN TRANSACTION;

    -- Protege las tablas conservadas frente a dependencias nuevas entre ellas y las tablas que se vacían.
    IF EXISTS
    (
        SELECT 1
        FROM sys.foreign_keys AS fk
        INNER JOIN @Plan AS hija ON hija.ObjetoId = fk.parent_object_id
        INNER JOIN @Plan AS padre ON padre.ObjetoId = fk.referenced_object_id
        WHERE hija.Accion = N'Conservar' AND padre.Accion IN (N'Vaciar', N'Vaciar salvo tarifario', N'Vaciar auditoría')
          AND NOT (hija.Tabla = N'Tarifario' AND padre.Tabla = N'Cliente' AND fk.name = N'FK_Tarifario_Cliente')
    )
        THROW 51002, N'Una tabla protegida depende de datos que se van a limpiar. Revisa las claves foráneas.', 1;

    -- Los disparadores de facturación reconstruyen vínculos al eliminar comprobantes.
    -- Durante el reinicio se suspenden únicamente estos dos y conservan su estado original.
    DECLARE @TriggerComprobante BIT = 0, @TriggerVinculo BIT = 0;
    IF EXISTS (SELECT 1 FROM sys.triggers WHERE object_id = OBJECT_ID(N'dbo.tr_ComprobanteHYT_FacturadoOC') AND is_disabled = 0)
    BEGIN
        DISABLE TRIGGER dbo.tr_ComprobanteHYT_FacturadoOC ON dbo.ComprobanteHYT;
        SET @TriggerComprobante = 1;
    END;
    IF EXISTS (SELECT 1 FROM sys.triggers WHERE object_id = OBJECT_ID(N'dbo.tr_ComprobanteHYTPresupuesto_FacturadoOC') AND is_disabled = 0)
    BEGIN
        DISABLE TRIGGER dbo.tr_ComprobanteHYTPresupuesto_FacturadoOC ON dbo.ComprobanteHYTPresupuesto;
        SET @TriggerVinculo = 1;
    END;

    -- Las claves foráneas permanecen activas. Se eliminan primero las tablas hijas.
    DECLARE @Tabla SYSNAME, @ObjetoId INT, @Comando NVARCHAR(MAX), @ResembrarDesde BIGINT;
    WHILE EXISTS (SELECT 1 FROM @Plan WHERE Eliminada = 0 AND Accion IN (N'Vaciar', N'Vaciar salvo tarifario'))
    BEGIN
        SELECT @Tabla = NULL, @ObjetoId = NULL;
        SELECT TOP (1) @Tabla = tarea.Tabla, @ObjetoId = tarea.ObjetoId
        FROM @Plan AS tarea
        WHERE tarea.Eliminada = 0 AND tarea.Accion IN (N'Vaciar', N'Vaciar salvo tarifario')
          AND NOT EXISTS
          (
              SELECT 1
              FROM sys.foreign_keys AS fk
              INNER JOIN @Plan AS hija ON hija.ObjetoId = fk.parent_object_id
              WHERE fk.referenced_object_id = tarea.ObjetoId AND hija.Eliminada = 0
                AND hija.Accion IN (N'Vaciar', N'Vaciar salvo tarifario')
          )
        ORDER BY tarea.Tabla;

        IF @Tabla IS NULL
            THROW 51003, N'Hay una dependencia circular entre las tablas por limpiar.', 1;

        SET @ResembrarDesde = 0;
        IF @Tabla = N'Cliente'
        BEGIN
            DELETE cliente
            FROM dbo.Cliente AS cliente WITH (TABLOCKX)
            WHERE NOT EXISTS
                (SELECT 1 FROM dbo.Tarifario AS tarifa WITH (HOLDLOCK) WHERE tarifa.ClienteId = cliente.ClienteId);
            SELECT @ResembrarDesde = COALESCE(MAX(ClienteId), 0) FROM dbo.Cliente;
        END
        ELSE
        BEGIN
            SET @Comando = N'DELETE FROM dbo.' + QUOTENAME(@Tabla) + N' WITH (TABLOCKX);';
            EXEC sys.sp_executesql @Comando;
        END;

        -- Una identidad sin uso ya entrega 1. Tras DELETE, RESEED 0 entrega 1 en el siguiente INSERT.
        IF EXISTS (SELECT 1 FROM sys.identity_columns WHERE object_id = @ObjetoId AND last_value IS NOT NULL)
        BEGIN
            SET @Comando = N'DBCC CHECKIDENT (N''dbo.' + QUOTENAME(@Tabla) + N''', RESEED, '
                + CONVERT(NVARCHAR(20), @ResembrarDesde) + N') WITH NO_INFOMSGS;';
            EXEC sys.sp_executesql @Comando;
        END;

        UPDATE @Plan SET Eliminada = 1 WHERE ObjetoId = @ObjetoId;
    END;

    -- TRUNCATE reinicia la identidad sin desactivar el disparador de auditoría inmutable.
    TRUNCATE TABLE dbo.EventoAuditoria;

    UPDATE dbo.NumeracionInterna SET UltimoNumero = 0 WHERE TipoRegistro IN (N'PRESUPUESTO', N'OC_CLIENTE');
    INSERT INTO dbo.NumeracionInterna (TipoRegistro, Prefijo, UltimoNumero)
    SELECT inicial.TipoRegistro, inicial.Prefijo, 0
    FROM (VALUES (N'PRESUPUESTO', N'PPTO-'), (N'OC_CLIENTE', N'OC-')) AS inicial(TipoRegistro, Prefijo)
    WHERE NOT EXISTS (SELECT 1 FROM dbo.NumeracionInterna AS contador WHERE contador.TipoRegistro = inicial.TipoRegistro);

    UPDATE dbo.PresupuestoCorrelativoSerie SET Ultimo = 0 WHERE TipoAtencion IN (N'EMERGENCIA', N'INVITACION');
    INSERT INTO dbo.PresupuestoCorrelativoSerie (TipoAtencion, Ultimo)
    SELECT inicial.TipoAtencion, 0
    FROM (VALUES (N'EMERGENCIA'), (N'INVITACION')) AS inicial(TipoAtencion)
    WHERE NOT EXISTS (SELECT 1 FROM dbo.PresupuestoCorrelativoSerie AS contador WHERE contador.TipoAtencion = inicial.TipoAtencion);

    UPDATE dbo.PresupuestoCorrelativoGlobal SET Ultimo = 0 WHERE Id = 1;
    DELETE FROM dbo.PresupuestoCorrelativoMensual;
    ALTER SEQUENCE dbo.SecuenciaCodigoCliente RESTART WITH 1;
    ALTER SEQUENCE dbo.SecuenciaCodigoTienda RESTART WITH 1;
    ALTER SEQUENCE dbo.SecuenciaCodigoInterno RESTART WITH 1;
    -- Planilla, CTS y Gratificaciones calculan MAX(NumeroPlan) + 1 y Pensiones usa una identidad.
    -- Los códigos y las secuencias de los catálogos conservados siguen su numeración.

    IF @TriggerVinculo = 1
        ENABLE TRIGGER dbo.tr_ComprobanteHYTPresupuesto_FacturadoOC ON dbo.ComprobanteHYTPresupuesto;
    IF @TriggerComprobante = 1
        ENABLE TRIGGER dbo.tr_ComprobanteHYT_FacturadoOC ON dbo.ComprobanteHYT;

    COMMIT TRANSACTION;
    PRINT N'Limpieza terminada. Los correlativos de los módulos vaciados quedaron reiniciados.';
END TRY
BEGIN CATCH
    IF XACT_STATE() <> 0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
