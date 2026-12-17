-- Firma: FRANCO LARA | Create date: 17/12/2026 | Actualiza producción de la versión 614d6bb4 a la 02673626: correcciones de presupuesto, filtro cliente/tienda, cantidad y subida de OC, cuadros de seguimiento y FICO.

-- Fuente: Script/098_CantidadOrdenCompraCliente.sql
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Incorpora la cantidad opcional de la OC sin rellenar registros históricos.
USE [SistemaWebHYT];
GO
SET NOCOUNT ON;

IF COL_LENGTH(N'dbo.OrdenCompraCliente', N'Cantidad') IS NULL
    ALTER TABLE dbo.OrdenCompraCliente ADD Cantidad DECIMAL(19,2) NULL;
GO

-- Fuente: Script/100_FechaSubidaPlataformaOC.sql
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Agrega la fecha de subida a plataforma sin asignar fechas a las OC históricas.
USE [SistemaWebHYT];
GO
SET NOCOUNT ON;

IF COL_LENGTH(N'dbo.OrdenCompraCliente',N'FechaSubidaPlataforma') IS NULL
    ALTER TABLE dbo.OrdenCompraCliente ADD FechaSubidaPlataforma DATE NULL;
GO

-- Fuente: Script/102_CorreccionesPresupuesto.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Habilita correcciones, baja lógica y unicidad de números vigentes. Retira el historial de impresiones.
USE [SistemaWebHYT];
GO
SET NOCOUNT ON;
SET XACT_ABORT ON;
SET QUOTED_IDENTIFIER ON;
SET ANSI_NULLS ON;
GO
IF COL_LENGTH(N'dbo.Presupuesto',N'FechaEliminacion') IS NULL
    ALTER TABLE dbo.Presupuesto ADD FechaEliminacion DATETIME2(3) NULL;
GO
BEGIN TRY
    BEGIN TRANSACTION;
    IF NOT EXISTS (SELECT 1 FROM sys.indexes AS i WHERE i.object_id=OBJECT_ID(N'dbo.Presupuesto')
        AND i.name=N'UX_Presupuesto_NumeroPresupuesto' AND i.has_filter=1)
    BEGIN
        DROP INDEX IF EXISTS UX_Presupuesto_NumeroPresupuesto ON dbo.Presupuesto;
        CREATE UNIQUE INDEX UX_Presupuesto_NumeroPresupuesto ON dbo.Presupuesto(NumeroPresupuesto)
            WHERE FechaEliminacion IS NULL;
    END;

    DECLARE @Nuevos TABLE (Codigo NVARCHAR(100));
    INSERT INTO dbo.Permiso (Codigo,Descripcion)
    OUTPUT inserted.Codigo INTO @Nuevos(Codigo)
    SELECT permiso.Codigo,permiso.Descripcion
    FROM (VALUES (N'PRESUPUESTOS.CAMBIAR_TIPO',N'Cambiar tipo de atención de un presupuesto registrado'),
                 (N'PRESUPUESTOS.ELIMINAR',N'Eliminar un presupuesto registrado')) AS permiso(Codigo,Descripcion)
    WHERE NOT EXISTS (SELECT 1 FROM dbo.Permiso AS actual WHERE actual.Codigo=permiso.Codigo);

    INSERT INTO dbo.RolPermiso (RoleId,CodigoPermiso)
    SELECT rol.Id,nuevo.Codigo FROM dbo.AspNetRoles AS rol CROSS JOIN @Nuevos AS nuevo
    WHERE rol.NormalizedName=N'ADMINISTRADOR';

    DROP PROCEDURE IF EXISTS dbo.spu_Presupuesto_ObtenerImpresion;
    DROP PROCEDURE IF EXISTS dbo.spu_Presupuesto_ListarImpresiones;
    -- Una base con copias históricas requiere una purga autorizada por separado.
    IF OBJECT_ID(N'dbo.ImpresionPresupuesto',N'U') IS NOT NULL
        EXEC sys.sp_executesql N'IF NOT EXISTS (SELECT 1 FROM dbo.ImpresionPresupuesto WITH (TABLOCKX,HOLDLOCK)) DROP TABLE dbo.ImpresionPresupuesto;';
    COMMIT TRANSACTION;
END TRY
BEGIN CATCH
    IF XACT_STATE()<>0 ROLLBACK TRANSACTION;
    DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
    SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
    RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
END CATCH;
GO

-- Fuente: Funciones/fn_Presupuesto_NumeroSerie.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Comparte el formato del correlativo entre alta, vista previa y corrección.
USE [SistemaWebHYT];
GO
CREATE OR ALTER FUNCTION dbo.fn_Presupuesto_NumeroSerie(@Tipo NVARCHAR(20), @Secuencia BIGINT)
RETURNS NVARCHAR(40)
AS
BEGIN
    RETURN CASE WHEN @Secuencia>0 THEN
        CONCAT(CASE WHEN @Tipo=N'EMERGENCIA' THEN N'PS ' ELSE N'PPTO ' END,
            CASE WHEN @Secuencia<1000000 THEN RIGHT(CONCAT(N'000000',@Secuencia),6)
                 ELSE CONVERT(NVARCHAR(20),@Secuencia) END) END;
END;
GO

-- Fuente: Funciones/fn_Presupuesto_Correccion.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Centraliza la elegibilidad, la ejecución automática y el efecto previsto sobre las series.
USE [SistemaWebHYT];
GO
CREATE OR ALTER FUNCTION dbo.fn_Presupuesto_Correccion(@PresupuestoId BIGINT, @RevisionId BIGINT)
RETURNS TABLE
AS
RETURN
(
    SELECT destino.TipoAtencion AS TipoDestino,
        dbo.fn_Presupuesto_NumeroSerie(destino.TipoAtencion,
            NULLIF(destino.Ultimo,9223372036854775807)+1) AS NumeroDestino,
        CONVERT(BIT,CASE WHEN p.NumeroPresupuesto=dbo.fn_Presupuesto_NumeroSerie(p.TipoAtencion,origen.Ultimo)
            THEN 1 ELSE 0 END) AS LiberaNumero,
        CONVERT(BIT,CASE WHEN EXISTS (SELECT 1 FROM dbo.CostoProveedorPresupuesto AS costo
            WHERE costo.PresupuestoId=p.PresupuestoId) THEN 0 ELSE 1 END) AS PuedeEliminar,
        e.EjecucionId AS EjecucionAutomaticaId
    FROM dbo.Presupuesto AS p
    INNER JOIN dbo.PresupuestoRevision AS r ON r.PresupuestoId=p.PresupuestoId AND r.RevisionId=@RevisionId
    INNER JOIN dbo.PresupuestoCorrelativoSerie AS origen ON origen.TipoAtencion=p.TipoAtencion
    INNER JOIN dbo.PresupuestoCorrelativoSerie AS destino ON destino.TipoAtencion<>p.TipoAtencion
    LEFT JOIN dbo.Ejecucion AS e ON e.PresupuestoId=p.PresupuestoId
    WHERE p.PresupuestoId=@PresupuestoId AND p.FechaEliminacion IS NULL AND r.Estado=N'BORRADOR'
        AND NOT EXISTS (SELECT 1 FROM dbo.PresupuestoRevision AS otra WHERE otra.PresupuestoId=p.PresupuestoId
            AND (otra.NumeroRevision>r.NumeroRevision OR otra.FechaEnvio IS NOT NULL OR otra.Estado<>N'BORRADOR'))
        AND NOT EXISTS (SELECT 1 FROM dbo.GuiaConformidad AS guia WHERE guia.PresupuestoId=p.PresupuestoId)
        AND NOT EXISTS (SELECT 1 FROM dbo.OrdenCompraCliente AS oc WHERE oc.PresupuestoId=p.PresupuestoId)
        AND NOT EXISTS (SELECT 1 FROM dbo.ComprobanteHYTPresupuesto AS vinculo WHERE vinculo.PresupuestoId=p.PresupuestoId)
        AND (e.EjecucionId IS NULL OR (p.TipoAtencion=N'EMERGENCIA' AND EXISTS
            (SELECT 1 FROM dbo.EventoAuditoria AS evento WHERE evento.Entidad=N'Ejecucion'
                AND evento.RegistroId=CONVERT(NVARCHAR(100),e.EjecucionId) AND evento.Accion=N'CREAR'
                AND evento.Motivo=N'Registro automático al guardar la cotización de emergencia.')))
);
GO

-- Fuente: StoreProcedure/spu_Presupuesto_Corregir.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Corrige el tipo o elimina lógicamente con control de versión, series independientes, ejecución y auditoría.
USE [SistemaWebHYT];
GO
SET QUOTED_IDENTIFIER ON;
SET ANSI_NULLS ON;
GO
CREATE OR ALTER PROCEDURE dbo.spu_Presupuesto_Corregir
    @UsuarioId NVARCHAR(128), @CorrelacionId UNIQUEIDENTIFIER,
    @PresupuestoId BIGINT, @RevisionId BIGINT, @VersionOriginal BINARY(8), @VersionPresupuesto BINARY(8),
    @Accion NVARCHAR(20), @Motivo NVARCHAR(1000), @LiberaNumero BIT,
    @NumeroDestino NVARCHAR(40)=NULL, @FechaEjecucion DATE=NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT=0;
    BEGIN TRY
        IF @@TRANCOUNT<>0 THROW 51302,N'[HYT_VALIDACION] La operación administra su transacción.',1;
        IF @Accion IS NULL OR @Accion NOT IN (N'CAMBIAR_TIPO',N'ELIMINAR')
            OR dbo.fn_HYTPermiso(@UsuarioId,N'PRESUPUESTOS.CONSULTAR')=0
            OR dbo.fn_HYTPermiso(@UsuarioId,CONCAT(N'PRESUPUESTOS.',@Accion))=0
            THROW 51700,N'[HYT_PERMISO] No tiene permiso para esta acción.',1;
        SET @Motivo=NULLIF(TRIM(NCHAR(9)+NCHAR(10)+NCHAR(13)+N' ' FROM @Motivo),N'');
        IF @Motivo IS NULL THROW 51305,N'[HYT_VALIDACION] Indica el motivo de la operación.',1;

        BEGIN TRANSACTION;
        SET @Propia=1;
        DECLARE @Numero NVARCHAR(40), @Tipo NVARCHAR(20), @Descripcion NVARCHAR(1500),
            @Responsable NVARCHAR(150), @FechaAnterior DATE, @EjecucionId BIGINT, @Registro NVARCHAR(100),
            @Destino NVARCHAR(20), @Siguiente NVARCHAR(40), @Liberar BIT, @Eliminable BIT,
            @Cambios NVARCHAR(MAX), @Estado NVARCHAR(30), @Ahora DATETIME2(3)=SYSUTCDATETIME();
        SELECT @Numero=p.NumeroPresupuesto, @Tipo=p.TipoAtencion, @Descripcion=p.Descripcion
        FROM dbo.Presupuesto AS p WITH (XLOCK,HOLDLOCK)
        WHERE p.PresupuestoId=@PresupuestoId AND p.VersionFila=@VersionPresupuesto AND p.FechaEliminacion IS NULL;
        SELECT @Responsable=r.Encargado, @FechaAnterior=r.FechaEjecucion
        FROM dbo.PresupuestoRevision AS r WITH (UPDLOCK,HOLDLOCK)
        WHERE r.PresupuestoId=@PresupuestoId AND r.RevisionId=@RevisionId AND r.VersionFila=@VersionOriginal;
        IF @@ROWCOUNT=0 OR @Numero IS NULL
            THROW 51309,N'[HYT_CONCURRENCIA] El presupuesto cambió. Vuelve a consultarlo.',1;

        -- El mismo orden de bloqueo para ambos sentidos evita tomar las series en orden inverso.
        DECLARE @Contador BIGINT;
        SELECT @Contador=serie.Ultimo FROM dbo.PresupuestoCorrelativoSerie AS serie WITH (UPDLOCK,HOLDLOCK)
        WHERE serie.TipoAtencion=N'EMERGENCIA';
        SELECT @Contador=serie.Ultimo FROM dbo.PresupuestoCorrelativoSerie AS serie WITH (UPDLOCK,HOLDLOCK)
        WHERE serie.TipoAtencion=N'INVITACION';
        SELECT @Destino=c.TipoDestino, @Siguiente=c.NumeroDestino, @Liberar=c.LiberaNumero,
            @Eliminable=c.PuedeEliminar, @EjecucionId=c.EjecucionAutomaticaId
        FROM dbo.fn_Presupuesto_Correccion(@PresupuestoId,@RevisionId) AS c;
        IF @Destino IS NULL OR (@Accion=N'ELIMINAR' AND @Eliminable=0)
            THROW 51305,N'[HYT_VALIDACION] El presupuesto ya no admite esta acción. Vuelve a consultarlo.',1;
        IF @LiberaNumero IS DISTINCT FROM @Liberar OR (@Accion=N'CAMBIAR_TIPO'
            AND (@Siguiente IS NULL OR @NumeroDestino IS DISTINCT FROM @Siguiente))
            THROW 51309,N'[HYT_CONCURRENCIA] Cambió el correlativo. Vuelve a abrir la confirmación para revisar los números.',1;
        IF @Accion=N'ELIMINAR'
            SELECT @Destino=NULL,@Siguiente=NULL;
        IF @Destino=N'EMERGENCIA' AND @FechaEjecucion IS NULL
            THROW 51305,N'[HYT_VALIDACION] Indica la fecha de ejecución de la emergencia.',1;
        IF @Destino IS NULL OR @Destino<>N'EMERGENCIA' SET @FechaEjecucion=NULL;

        IF @Liberar=1
            UPDATE dbo.PresupuestoCorrelativoSerie SET Ultimo=Ultimo-1 WHERE TipoAtencion=@Tipo;
        IF @Destino IS NOT NULL
            UPDATE dbo.PresupuestoCorrelativoSerie SET Ultimo=Ultimo+1 WHERE TipoAtencion=@Destino;

        UPDATE dbo.Presupuesto
        SET TipoAtencion=COALESCE(@Destino,@Tipo), NumeroPresupuesto=COALESCE(@Siguiente,@Numero),
            FechaEliminacion=CASE WHEN @Accion=N'ELIMINAR' THEN @Ahora END,
            FechaActualizacion=@Ahora, UsuarioActualizacion=@UsuarioId
        WHERE PresupuestoId=@PresupuestoId;
        UPDATE dbo.PresupuestoRevision
        SET NumeroCotizacionCliente=COALESCE(@Siguiente,NumeroCotizacionCliente),
            FechaEjecucion=@FechaEjecucion, FechaActualizacion=@Ahora, UsuarioActualizacion=@UsuarioId
        WHERE RevisionId=@RevisionId;

        IF @EjecucionId IS NOT NULL
        BEGIN
            SET @Registro=CONVERT(NVARCHAR(100),@EjecucionId);
            SELECT @Estado=e.Estado, @Cambios=(SELECT e.PresupuestoId,e.Responsable,e.FechaProgramada,
                e.FechaInicioReal,e.FechaTerminoReal,e.Descripcion FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES)
            FROM dbo.Ejecucion AS e WHERE e.EjecucionId=@EjecucionId;
            DELETE FROM dbo.Ejecucion WHERE EjecucionId=@EjecucionId AND PresupuestoId=@PresupuestoId;
            EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@CorrelacionId,N'Ejecucion',@Registro,N'ELIMINAR',
                @Estado,NULL,NULL,@Motivo,@Cambios;
        END;
        IF @Destino=N'EMERGENCIA'
        BEGIN
            INSERT INTO dbo.Ejecucion (PresupuestoId,Responsable,FechaInicioReal,FechaTerminoReal,Descripcion,Estado,UsuarioRegistro)
            VALUES (@PresupuestoId,@Responsable,@FechaEjecucion,@FechaEjecucion,@Descripcion,N'TERMINADA',@UsuarioId);
            SET @Registro=CONVERT(NVARCHAR(100),SCOPE_IDENTITY());
            SET @Cambios=(SELECT @RevisionId AS RevisionId,@FechaEjecucion AS FechaInicioReal,@FechaEjecucion AS FechaTerminoReal
                FOR JSON PATH,WITHOUT_ARRAY_WRAPPER);
            EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@CorrelacionId,N'Ejecucion',@Registro,N'CREAR',
                NULL,N'TERMINADA',NULL,N'Registro automático al guardar la cotización de emergencia.',@Cambios;
        END;
        SET @Registro=CONVERT(NVARCHAR(100),@PresupuestoId);
        SET @Estado=CASE WHEN @Destino IS NULL THEN N'ELIMINADO' ELSE N'BORRADOR' END;
        SET @Cambios=(SELECT @RevisionId AS RevisionId,@Tipo AS TipoAnterior,@Destino AS TipoNuevo,
            @Numero AS NumeroAnterior,@Siguiente AS NumeroNuevo,@Liberar AS NumeroLiberado,
            @FechaAnterior AS EjecucionAnterior,@FechaEjecucion AS EjecucionNueva
            FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@CorrelacionId,N'Presupuesto',@Registro,@Accion,
            N'BORRADOR',@Estado,NULL,@Motivo,@Cambios;
        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @Propia=1 AND XACT_STATE()<>0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO
GRANT EXECUTE ON OBJECT::dbo.spu_Presupuesto_Corregir TO hyt_app_executor;
GO

-- Fuente: StoreProcedure/spu_Presupuesto_Guardar.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Valida la vigencia, conserva el tipo al editar y comparte el formato de la serie.
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Usa la intercalacion de HYT al validar unidades del formato Anterior.
-- Firma: FRANCO LARA | Create date: 08/12/2026 | Registra y audita la ejecucion terminada al guardar una emergencia con fecha y sin ejecucion previa. Corrige las fechas reales de la ejecucion automatica cuando cambia la fecha de la cotizacion.
-- Firma: FRANCO LARA | Create date: 03/12/2026 | Actualiza la dirección fiscal y el ubigeo del cliente. Guarda el tipo de formato y valida material o unidad según el detalle.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Asigna PS o PPTO con contador propio y protege el tipo del numero emitido y registra la posicion del maestro de materiales. Conserva el formato historico de las partidas con posicion entera en el maestro.
-- Firma: FRANCO LARA | Create date: 30/11/2026 | Asigna un correlativo global sin reinicio por mes ni año.
-- Firma: FRANCO LARA | Create date: 17/11/2026 | Conserva la firma elegida y sus metadatos en la revisión del presupuesto.
-- Firma: FRANCO LARA | Create date: 10/11/2026 | Asigna el número de presupuesto como número de cotización al guardar.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Guarda borrador o nueva revisión con snapshots, cálculo a dos decimales, concurrencia y auditoría.
-- =============================================
-- Firma: FRANCO LARA | Create date: 05/11/2026 | Ubigeo, consideraciones y detalle neto editable con referencia tarifaria del material validada.
-- Firma: FRANCO LARA | Create date: 06/11/2026 | Numeración visible del presupuesto por año/mes de registro en Lima y correlativo mensual y nombre completo del tipo de servicio. Edición directa de OBSERVADO conservando su estado y auditoría. Posición desde código interno del material y centro FICO desde tienda.
-- Firma: FRANCO LARA | Create date: 07/11/2026 | Valida por separado el registro y la edición del presupuesto.
USE [SistemaWebHYT];
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
CREATE OR ALTER PROCEDURE dbo.spu_Presupuesto_Guardar
    @UsuarioId NVARCHAR(128),@CorrelacionId UNIQUEIDENTIFIER,@Datos NVARCHAR(MAX),
    @PresupuestoId BIGINT=NULL,@RevisionId BIGINT=NULL,@VersionOriginal BINARY(8)=NULL,
    @VersionPresupuesto BINARY(8)=NULL,@NuevaRevision BIT=0
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT=0;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,CASE WHEN @PresupuestoId IS NULL THEN N'PRESUPUESTOS.CREAR' ELSE N'PRESUPUESTOS.MODIFICAR' END) = 0
            THROW 51700,N'[HYT_PERMISO] No tiene permiso para esta acción.',1;
        IF @@TRANCOUNT<>0 THROW 51302,N'[HYT_VALIDACION] La operación administra su transacción.',1;
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario
            INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'PRESUPUESTOS.EDITAR')
            THROW 51300,N'[HYT_PERMISO] No tiene permiso para guardar presupuestos.',1;
        IF ISJSON(@Datos)<>1 OR LEFT(LTRIM(@Datos),1)<>N'{' THROW 51303,N'[HYT_VALIDACION] Datos no válidos.',1;
        IF (@PresupuestoId IS NULL AND (@RevisionId IS NOT NULL OR @NuevaRevision=1)) OR (@PresupuestoId IS NOT NULL AND @RevisionId IS NULL)
            THROW 51304,N'[HYT_VALIDACION] Revisa el presupuesto y revisión.',1;
        DECLARE @ClienteId BIGINT=TRY_CONVERT(BIGINT,JSON_VALUE(@Datos,N'$.ClienteId')),
            @TiendaId BIGINT=TRY_CONVERT(BIGINT,JSON_VALUE(@Datos,N'$.TiendaId')),
            @Tipo NVARCHAR(20)=JSON_VALUE(@Datos,N'$.TipoAtencion'),
            @Formato NVARCHAR(4000)=NULLIF(JSON_VALUE(@Datos,N'$.Revision.TipoFormato'),N''),
            @Descripcion NVARCHAR(1500)=NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos,N'$.Descripcion'))),N''),
            @Emision DATE=TRY_CONVERT(DATE,JSON_VALUE(@Datos,N'$.Revision.FechaEmision'),23),
            @Moneda NVARCHAR(3)=JSON_VALUE(@Datos,N'$.Revision.CodigoMoneda'),
            @TipoIGV NVARCHAR(10)=JSON_VALUE(@Datos,N'$.Revision.CodigoTipoIGV'),
            @FechaSolicitud DATE=TRY_CONVERT(DATE,JSON_VALUE(@Datos,N'$.FechaSolicitud'),23);
        IF @ClienteId IS NULL OR @TiendaId IS NULL OR @Descripcion IS NULL OR @Emision IS NULL OR @Tipo IS NULL OR @Tipo NOT IN (N'INVITACION',N'EMERGENCIA')
            OR @Moneda IS NULL OR JSON_VALUE(@Datos,N'$.Revision.CodigoMoneda') NOT IN (N'PEN',N'USD') OR @TipoIGV IS NULL OR @TipoIGV NOT IN (N'CON_IGV',N'SIN_IGV')
            THROW 51305,N'[HYT_VALIDACION] Completa cliente, tienda, tipo, descripción, fecha, moneda y tratamiento IGV.',1;
        IF JSON_VALUE(@Datos,N'$.FechaSolicitud') IS NOT NULL AND @FechaSolicitud IS NULL
            THROW 51305,N'[HYT_VALIDACION] Fecha de solicitud no válida.',1;
        IF EXISTS (SELECT 1 FROM OPENJSON(@Datos) AS dato WHERE dato.[key]=N'Descripcion' AND LEN(dato.value)>1500)
            THROW 51306,N'[HYT_VALIDACION] La descripción excede 1500 caracteres.',1;
        IF JSON_QUERY(@Datos,N'$.Partidas') IS NULL OR LEFT(LTRIM(JSON_QUERY(@Datos,N'$.Partidas')),1)<>N'['
            THROW 51307,N'[HYT_VALIDACION] Indica las partidas, incluso cuando el borrador está vacío.',1;
        IF (SELECT COUNT_BIG(1) FROM OPENJSON(@Datos,N'$.Partidas'))>500
            THROW 51307,N'[HYT_VALIDACION] El presupuesto admite hasta 500 partidas.',1;
        IF EXISTS (SELECT 1 FROM OPENJSON(@Datos,N'$.Partidas') AS elemento WHERE elemento.type<>5)
            THROW 51307,N'[HYT_VALIDACION] Una partida no tiene el formato esperado.',1;
        DECLARE @Campos TABLE (Nombre NVARCHAR(80) NOT NULL,Limite INT NOT NULL);
        INSERT INTO @Campos (Nombre,Limite) VALUES
            (N'NumeroCotizacionCliente',60),(N'Trimestre',40),(N'VigenciaTexto',100),(N'CodigoSAPProveedor',60),(N'ContratoMarco',60),
            (N'Especialidad',150),(N'Coordinador',150),(N'Encargado',150),(N'Firmante',150),(N'CargoFirmante',150),(N'ZonaTexto',200),(N'Consideraciones',20000);
        IF EXISTS (SELECT 1 FROM OPENJSON(@Datos,N'$.Revision') AS dato INNER JOIN @Campos AS campo ON campo.Nombre=dato.[key] COLLATE DATABASE_DEFAULT WHERE LEN(dato.value)>campo.Limite)
            THROW 51306,N'[HYT_VALIDACION] Un campo de cabecera excede su longitud permitida.',1;
        DECLARE @FechaEjecucion DATE=TRY_CONVERT(DATE,NULLIF(TRIM(JSON_VALUE(@Datos,N'$.Revision.FechaEjecucion')),N''),23);
        IF NULLIF(TRIM(JSON_VALUE(@Datos,N'$.Revision.FechaEjecucion')),N'') IS NOT NULL AND @FechaEjecucion IS NULL
            THROW 51305,N'[HYT_VALIDACION] Fecha de ejecución no válida.',1;
        BEGIN TRANSACTION;
        SET @Propia=1;
        DECLARE @Anterior NVARCHAR(MAX),@AnteriorRevision NVARCHAR(MAX),@AnteriorPartidas NVARCHAR(MAX),@Estado NVARCHAR(20),
            @MonedaAnterior NVARCHAR(3),@ClienteAnterior BIGINT,@TiendaAnterior BIGINT,@TipoAnterior NVARCHAR(20),@NumeroRevision INT,
            @NumeroAnterior NVARCHAR(40),@RevisionOrigen BIGINT=@RevisionId,@Registro NVARCHAR(100),@Accion NVARCHAR(60),@EsNuevo BIT=CASE WHEN @PresupuestoId IS NULL THEN 1 ELSE 0 END;
        IF @EsNuevo=0
        BEGIN
            SELECT @Anterior=(SELECT p.ClienteId,p.TiendaId,p.TipoAtencion,p.Descripcion,p.FechaSolicitud FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES),
                @ClienteAnterior=p.ClienteId,@TiendaAnterior=p.TiendaId,@TipoAnterior=p.TipoAtencion,@NumeroAnterior=p.NumeroPresupuesto
            FROM dbo.Presupuesto AS p WITH (UPDLOCK,HOLDLOCK) WHERE p.PresupuestoId=@PresupuestoId AND p.FechaEliminacion IS NULL AND p.VersionFila=@VersionPresupuesto;
            IF @Anterior IS NULL THROW 51309,N'[HYT_CONCURRENCIA] El presupuesto cambió. Vuelve a consultarlo.',1;
            IF @TipoAnterior <> @Tipo
                THROW 51305, N'[HYT_VALIDACION] El tipo no puede cambiar después de asignar un número de serie.', 1;
            SELECT @Estado=r.Estado,@MonedaAnterior=r.CodigoMoneda,
                @AnteriorRevision=(SELECT r.RevisionId,r.NumeroRevision,r.FechaEmision,r.NumeroCotizacionCliente,r.ClienteNombre,r.ClienteDocumento,r.ClienteDireccion,r.TiendaNombre,r.TiendaDireccion,
                    r.FechaEjecucion,r.Trimestre,r.VigenciaTexto,r.CodigoSAPProveedor,r.ContratoMarco,r.Especialidad,r.Coordinador,r.Encargado,r.Consideraciones,r.Firmante,r.CargoFirmante,
                    r.CodigoMoneda,r.CodigoTipoIGV,r.FechaDesdeTasaIGV,r.TasaIGVAplicada,r.Subtotal,r.Impuesto,r.Total,r.ZonaTexto,r.EmpresaSnapshotJson,r.DescripcionTrabajo,r.SimboloMoneda,r.TiendaCodigo,r.TipoFormato,r.Estado FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES)
            FROM dbo.PresupuestoRevision AS r WITH (UPDLOCK,HOLDLOCK)
            WHERE r.PresupuestoId=@PresupuestoId AND r.RevisionId=@RevisionId AND r.VersionFila=@VersionOriginal;
            IF @Estado IS NULL THROW 51309,N'[HYT_CONCURRENCIA] La revisión cambió o no pertenece al presupuesto.',1;
            IF EXISTS (SELECT 1 FROM dbo.OrdenCompraCliente AS oc WITH (HOLDLOCK) WHERE oc.PresupuestoId=@PresupuestoId)
                THROW 51310,N'[HYT_VALIDACION] El presupuesto vinculado a una OC no admite cambios ni nuevas revisiones.',1;
            IF @Estado=N'CANCELADO' OR (@NuevaRevision=0 AND @Estado NOT IN (N'BORRADOR',N'OBSERVADO')) OR (@NuevaRevision=1 AND @Estado=N'BORRADOR')
                THROW 51310,N'[HYT_VALIDACION] Edita solo el registrado u observado; para una revisión enviada crea una nueva revisión.',1;
            IF EXISTS (SELECT 1 FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=@PresupuestoId AND r.NumeroRevision>(SELECT origen.NumeroRevision FROM dbo.PresupuestoRevision AS origen WHERE origen.RevisionId=@RevisionId))
                THROW 51310,N'[HYT_VALIDACION] Abre la revisión más reciente del presupuesto.',1;
            IF (@ClienteAnterior<>@ClienteId OR @TiendaAnterior<>@TiendaId OR @TipoAnterior<>@Tipo)
                AND (@NuevaRevision=1 OR EXISTS (SELECT 1 FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=@PresupuestoId AND r.Estado<>N'BORRADOR') OR EXISTS (SELECT 1 FROM dbo.GuiaConformidad AS g WHERE g.PresupuestoId=@PresupuestoId))
                THROW 51310,N'[HYT_VALIDACION] No se puede cambiar cliente, tienda o tipo cuando ya existe historial enviado o guía.',1;
            IF @MonedaAnterior<>@Moneda AND COALESCE(JSON_VALUE(@Datos,N'$.RevalorizarMoneda'),N'false')<>N'true'
                THROW 51311,N'[HYT_VALIDACION] Confirma la revalorización de todas las partidas al cambiar la moneda.',1;
            SELECT @AnteriorPartidas=(SELECT p.NumeroLinea,p.Grupo,p.MaterialId,p.PartidaTarifarioId,p.Posicion,p.CodigoInterno,p.CodigoMaterialSAP,p.CentroSAPFICO,p.NumeroNecesidad,p.TipoServicio,p.Descripcion,p.Unidad,
                p.Cantidad,p.PrecioOrigen,p.CodigoMonedaOrigen,p.CodigoTipoIGVOrigen,p.PrecioUnitario,p.BaseImponible,p.Impuesto,p.Total,p.ZonasTexto,p.OrigenPrecio,p.MotivoPrecioManual
                FROM dbo.PresupuestoPartida AS p WHERE p.RevisionId=@RevisionId ORDER BY p.NumeroLinea FOR JSON PATH,INCLUDE_NULL_VALUES);
        END;
        IF NOT EXISTS (SELECT 1 FROM dbo.Cliente AS cliente WITH (HOLDLOCK) INNER JOIN dbo.Tienda AS tienda WITH (HOLDLOCK) ON tienda.ClienteId=cliente.ClienteId
            WHERE cliente.ClienteId=@ClienteId AND tienda.TiendaId=@TiendaId AND ((cliente.Activo=1 AND tienda.Activo=1) OR (@EsNuevo=0 AND @ClienteAnterior=@ClienteId AND @TiendaAnterior=@TiendaId)))
            THROW 51312,N'[HYT_VALIDACION] Revisa cliente y tienda; la tienda debe pertenecer al cliente.',1;
        DECLARE @DesdeTasa DATE,@Tasa DECIMAL(9,6);
        IF @EsNuevo=0 AND @NuevaRevision=0 AND CONVERT(DATE,JSON_VALUE(@AnteriorRevision,N'$.FechaEmision'),23)=@Emision
        BEGIN
            SET @DesdeTasa=CONVERT(DATE,JSON_VALUE(@AnteriorRevision,N'$.FechaDesdeTasaIGV'),23);
            SET @Tasa=CONVERT(DECIMAL(9,6),JSON_VALUE(@AnteriorRevision,N'$.TasaIGVAplicada'));
        END
        ELSE
            SELECT @DesdeTasa=tasa.FechaDesde,@Tasa=tasa.Valor FROM dbo.TasaIGV AS tasa WITH (HOLDLOCK) WHERE tasa.FechaDesde<=@Emision AND (tasa.FechaHasta IS NULL OR tasa.FechaHasta>@Emision);
        IF @Tasa IS NULL THROW 51313,N'[HYT_VALIDACION] No existe una tasa IGV configurada para la fecha de emisión.',1;
        CREATE TABLE #Lineas
        (
            NumeroLinea INT NOT NULL PRIMARY KEY,PartidaAnterior BIGINT NULL,Grupo NVARCHAR(200) NULL,MaterialId BIGINT NULL,PartidaTarifarioId BIGINT NULL,
            Posicion NVARCHAR(60) NULL,CodigoInterno NVARCHAR(60) NULL,CodigoMaterialSAP NVARCHAR(60) NULL,CentroSAPFICO NVARCHAR(50) NULL,NumeroNecesidad NVARCHAR(60) NULL,
            TipoServicio NVARCHAR(150) NULL,Descripcion NVARCHAR(1500) NULL,Unidad NVARCHAR(30) COLLATE DATABASE_DEFAULT NULL,Cantidad DECIMAL(19,6) NOT NULL,PrecioOrigen DECIMAL(19,6) NULL,
            CodigoMonedaOrigen NVARCHAR(3) NULL,CodigoTipoIGVOrigen NVARCHAR(10) NULL,PrecioUnitario DECIMAL(19,6) NULL,BaseImponible DECIMAL(19,2) NULL,Impuesto DECIMAL(19,2) NULL,
            Total DECIMAL(19,2) NULL,ZonasTexto NVARCHAR(1000) NULL,OrigenPrecio NVARCHAR(20) NULL,MotivoPrecioManual NVARCHAR(300) NULL,Conservar BIT NOT NULL DEFAULT 0
        );
        IF EXISTS (SELECT 1 FROM OPENJSON(@Datos,N'$.Partidas') WITH (Cantidad NVARCHAR(MAX),PrecioManual NVARCHAR(MAX)) AS entrada
            WHERE TRY_CONVERT(DECIMAL(19,6),entrada.Cantidad) IS NULL OR TRY_CONVERT(DECIMAL(19,6),entrada.Cantidad)<=0
            OR entrada.Cantidad LIKE N'%[^0-9.]%' OR (CHARINDEX(N'.',entrada.Cantidad)>0 AND LEN(entrada.Cantidad)-CHARINDEX(N'.',entrada.Cantidad)>2)
            OR (entrada.PrecioManual IS NOT NULL AND (TRY_CONVERT(DECIMAL(19,6),entrada.PrecioManual) IS NULL OR TRY_CONVERT(DECIMAL(19,6),entrada.PrecioManual)<0
                OR entrada.PrecioManual LIKE N'%[^0-9.]%' OR (CHARINDEX(N'.',entrada.PrecioManual)>0 AND LEN(entrada.PrecioManual)-CHARINDEX(N'.',entrada.PrecioManual)>2))))
            THROW 51314,N'[HYT_VALIDACION] Revisa cantidades y precios: positivos, hasta dos decimales y dentro del rango permitido.',1;
        IF EXISTS (SELECT 1 FROM OPENJSON(@Datos,N'$.Partidas') AS item CROSS APPLY OPENJSON(item.value) AS dato
            INNER JOIN (VALUES (N'Grupo',200),(N'Posicion',60),(N'CodigoInterno',60),(N'CodigoMaterialSAP',60),(N'CentroSAPFICO',50),(N'NumeroNecesidad',60),(N'TipoServicio',150),
                (N'Descripcion',1500),(N'Unidad',30),(N'ZonasTexto',1000),(N'MotivoPrecioManual',300)) AS limite(Nombre,Largo) ON limite.Nombre=dato.[key] COLLATE DATABASE_DEFAULT WHERE LEN(dato.value)>limite.Largo)
            THROW 51306,N'[HYT_VALIDACION] Un campo de partida excede su longitud permitida.',1;
        INSERT INTO #Lineas (NumeroLinea,PartidaAnterior,Grupo,MaterialId,PartidaTarifarioId,Posicion,CodigoInterno,CodigoMaterialSAP,CentroSAPFICO,NumeroNecesidad,TipoServicio,Descripcion,Unidad,Cantidad,PrecioOrigen,
            CodigoMonedaOrigen,CodigoTipoIGVOrigen,ZonasTexto,OrigenPrecio,MotivoPrecioManual)
        SELECT CONVERT(INT,item.[key])+1,dato.PartidaId,dato.Grupo,dato.MaterialId,dato.PartidaTarifarioId,dato.Posicion,dato.CodigoInterno,dato.CodigoMaterialSAP,dato.CentroSAPFICO,dato.NumeroNecesidad,dato.TipoServicio,
            NULLIF(LTRIM(RTRIM(dato.Descripcion)),N''),NULLIF(LTRIM(RTRIM(dato.Unidad)),N''),CONVERT(DECIMAL(19,6),dato.Cantidad),TRY_CONVERT(DECIMAL(19,6),dato.PrecioManual),dato.CodigoMonedaOrigen,dato.CodigoTipoIGVOrigen,
            dato.ZonasTexto,dato.OrigenPrecio,NULLIF(LTRIM(RTRIM(dato.MotivoPrecioManual)),N'')
        FROM OPENJSON(@Datos,N'$.Partidas') AS item CROSS APPLY OPENJSON(item.value) WITH
            (PartidaId BIGINT,Grupo NVARCHAR(200),MaterialId BIGINT,PartidaTarifarioId BIGINT,Posicion NVARCHAR(60),CodigoInterno NVARCHAR(60),CodigoMaterialSAP NVARCHAR(60),CentroSAPFICO NVARCHAR(50),NumeroNecesidad NVARCHAR(60),TipoServicio NVARCHAR(150),
            Descripcion NVARCHAR(1500),Unidad NVARCHAR(30),Cantidad NVARCHAR(MAX),PrecioManual NVARCHAR(MAX),CodigoMonedaOrigen NVARCHAR(3),CodigoTipoIGVOrigen NVARCHAR(10),ZonasTexto NVARCHAR(1000),OrigenPrecio NVARCHAR(20),MotivoPrecioManual NVARCHAR(300)) AS dato;
        IF @Formato NOT IN (N'NUEVO',N'ANTERIOR')
            OR (@Formato IS NULL AND JSON_VALUE(@Datos,N'$.DetalleNeto')=N'true' AND EXISTS (SELECT 1 FROM #Lineas))
            THROW 51317,N'[HYT_VALIDACION] Selecciona Nuevo o Anterior como tipo de formato para registrar ítems.',1;
        IF @Formato=N'NUEVO' AND EXISTS (SELECT 1 FROM #Lineas AS linea WHERE ISNULL(linea.MaterialId,0)<=0)
            THROW 51317,N'[HYT_VALIDACION] Selecciona un material en cada ítem del formato Nuevo.',1;
        IF JSON_VALUE(@Datos,N'$.DetalleNeto')=N'true' AND
            (@TipoIGV<>N'SIN_IGV' OR EXISTS(SELECT 1 FROM #Lineas AS linea WHERE linea.CodigoTipoIGVOrigen<>N'SIN_IGV'))
            THROW 51317,N'[HYT_VALIDACION] El detalle requiere precios sin IGV.',1;
        IF @Formato=N'ANTERIOR'
        BEGIN
            IF EXISTS (SELECT 1 FROM #Lineas AS linea WHERE linea.OrigenPrecio<>N'MANUAL')
                THROW 51317,N'[HYT_VALIDACION] El formato Anterior usa partidas manuales.',1;
            IF EXISTS (
                SELECT 1 FROM #Lineas AS linea
                WHERE NOT EXISTS (SELECT 1 FROM dbo.UnidadMedida AS unidad WITH (HOLDLOCK) WHERE unidad.Codigo=linea.Unidad AND unidad.Activo=1)
                  AND NOT EXISTS (SELECT 1 FROM dbo.PresupuestoPartida AS original
                    WHERE original.RevisionId=@RevisionOrigen AND original.PartidaId=linea.PartidaAnterior AND original.Unidad=linea.Unidad)
            )
                THROW 51317,N'[HYT_VALIDACION] Selecciona una unidad de medida del maestro para cada ítem.',1;
            UPDATE #Lineas SET MaterialId=NULL,PartidaTarifarioId=NULL,NumeroNecesidad=NULL,TipoServicio=NULL,
                Posicion=NULL,CodigoInterno=NULL,CodigoMaterialSAP=NULL,ZonasTexto=NULL;
        END;
        IF EXISTS (SELECT 1 FROM #Lineas AS linea WHERE linea.OrigenPrecio IS NULL OR linea.OrigenPrecio NOT IN (N'TARIFARIO',N'MANUAL'))
            THROW 51315,N'[HYT_VALIDACION] Selecciona el origen de precio de cada partida.',1;
        IF EXISTS (SELECT 1 FROM #Lineas AS linea WHERE linea.PartidaAnterior IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.PresupuestoPartida AS original WHERE original.PartidaId=linea.PartidaAnterior AND original.RevisionId=@RevisionOrigen))
            THROW 51315,N'[HYT_VALIDACION] Una partida anterior no pertenece a esta revisión.',1;
        IF EXISTS (SELECT linea.PartidaAnterior FROM #Lineas AS linea WHERE linea.PartidaAnterior IS NOT NULL GROUP BY linea.PartidaAnterior HAVING COUNT_BIG(1)>1)
            THROW 51315,N'[HYT_VALIDACION] No se puede repetir el identificador de una partida anterior.',1;
        UPDATE linea SET Conservar=1,MaterialId=original.MaterialId,PrecioOrigen=original.PrecioOrigen,CodigoMonedaOrigen=original.CodigoMonedaOrigen,CodigoTipoIGVOrigen=original.CodigoTipoIGVOrigen,
            Descripcion=COALESCE(linea.Descripcion,original.Descripcion),Unidad=COALESCE(linea.Unidad,original.Unidad),Posicion=COALESCE(linea.Posicion,original.Posicion),CodigoInterno=COALESCE(linea.CodigoInterno,original.CodigoInterno),
            CodigoMaterialSAP=COALESCE(linea.CodigoMaterialSAP,original.CodigoMaterialSAP),ZonasTexto=COALESCE(linea.ZonasTexto,original.ZonasTexto)
        FROM #Lineas AS linea INNER JOIN dbo.PresupuestoPartida AS original ON original.PartidaId=linea.PartidaAnterior AND original.RevisionId=@RevisionOrigen
        WHERE linea.OrigenPrecio=N'TARIFARIO' AND original.OrigenPrecio=N'TARIFARIO' AND linea.PartidaTarifarioId=original.PartidaTarifarioId AND original.CodigoMonedaOrigen=@Moneda AND @ClienteAnterior=@ClienteId;
        UPDATE linea SET MaterialId=material.MaterialId,PrecioOrigen=CASE WHEN @Moneda=N'USD' THEN tarifa.PrecioUSD ELSE tarifa.PrecioPEN END,CodigoMonedaOrigen=@Moneda,CodigoTipoIGVOrigen=tarifa.CodigoTipoIGV,
            Descripcion=COALESCE(linea.Descripcion,material.Descripcion),Unidad=COALESCE(linea.Unidad,unidad.Codigo),
            CodigoInterno=COALESCE(linea.CodigoInterno,material.CodigoInterno),CodigoMaterialSAP=COALESCE(linea.CodigoMaterialSAP,tarifa.CodigoMaterialSAP,material.CodigoMaterialSAP),
            TipoServicio=COALESCE(linea.TipoServicio,servicio.Descripcion),NumeroNecesidad=COALESCE(linea.NumeroNecesidad,tarifa.NumeroNecesidad),
            ZonasTexto=COALESCE(linea.ZonasTexto,(SELECT STRING_AGG(CONVERT(NVARCHAR(MAX),zona.Descripcion),N', ') FROM dbo.TarifarioPartidaZona AS vinculo INNER JOIN dbo.Zona AS zona ON zona.Id=vinculo.ZonaId WHERE vinculo.PartidaId=tarifa.PartidaId)),Conservar=1
        FROM #Lineas AS linea INNER JOIN dbo.TarifarioPartida AS tarifa WITH (HOLDLOCK) ON tarifa.PartidaId=linea.PartidaTarifarioId AND tarifa.Activo=1
        INNER JOIN dbo.TarifarioVersion AS version WITH (HOLDLOCK) ON version.VersionId=tarifa.VersionId AND version.Estado=N'VIGENTE'
        INNER JOIN dbo.Tarifario AS cabecera WITH (HOLDLOCK) ON cabecera.TarifarioId=version.TarifarioId AND cabecera.Activo=1 AND (cabecera.ClienteId IS NULL OR cabecera.ClienteId=@ClienteId)
        INNER JOIN dbo.ServicioMaterial AS material WITH (HOLDLOCK) ON material.MaterialId=tarifa.MaterialId AND material.Activo=1
        INNER JOIN dbo.UnidadMedida AS unidad WITH (HOLDLOCK) ON unidad.Id=material.UnidadMedidaId AND unidad.Activo=1
        LEFT JOIN dbo.TipoServicio AS servicio ON servicio.Id=tarifa.TipoServicioId
        WHERE linea.OrigenPrecio=N'TARIFARIO' AND linea.Conservar=0 AND (version.VigenciaDesde IS NULL OR version.VigenciaDesde<=@Emision) AND (version.VigenciaHasta IS NULL OR version.VigenciaHasta>=@Emision);
        IF EXISTS (SELECT 1 FROM #Lineas AS linea WHERE linea.OrigenPrecio=N'TARIFARIO' AND linea.Conservar=0)
            THROW 51316,N'[HYT_VALIDACION] Una tarifa no está disponible para este cliente o fecha. Revisa la selección.',1;
        IF EXISTS (SELECT 1 FROM #Lineas AS linea WHERE linea.Descripcion IS NULL OR linea.Unidad IS NULL OR linea.CodigoMonedaOrigen IS NULL OR linea.CodigoMonedaOrigen<>@Moneda
            OR linea.CodigoTipoIGVOrigen IS NULL OR linea.CodigoTipoIGVOrigen NOT IN (N'CON_IGV',N'SIN_IGV') OR (linea.OrigenPrecio=N'MANUAL' AND linea.PrecioOrigen IS NOT NULL AND linea.MotivoPrecioManual IS NULL))
            THROW 51317,N'[HYT_VALIDACION] Completa descripción, unidad, moneda, tratamiento IGV y motivo de precio manual.',1;
        IF EXISTS (SELECT 1 FROM #Lineas AS linea WHERE linea.OrigenPrecio=N'MANUAL' AND linea.MaterialId IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.ServicioMaterial AS material WHERE material.MaterialId=linea.MaterialId))
            THROW 51317,N'[HYT_VALIDACION] El material indicado no existe.',1;
        UPDATE linea
        SET CentroSAPFICO = tienda.CentroSAPFICO,
            Posicion = CASE WHEN material.MaterialId IS NULL THEN linea.Posicion
                            WHEN original.MaterialId = linea.MaterialId
                                AND NULLIF(original.Posicion, original.CodigoInterno) IS NOT NULL THEN original.Posicion
                            ELSE CONVERT(NVARCHAR(60), material.Posicion) END,
            CodigoInterno = COALESCE(material.CodigoInterno, linea.CodigoInterno)
        FROM #Lineas AS linea
        CROSS JOIN dbo.Tienda AS tienda
        LEFT JOIN dbo.ServicioMaterial AS material ON material.MaterialId = linea.MaterialId
        LEFT JOIN dbo.PresupuestoPartida AS original ON original.PartidaId = linea.PartidaAnterior
            AND original.RevisionId = @RevisionOrigen
        WHERE tienda.TiendaId = @TiendaId;
        IF EXISTS (SELECT 1 FROM #Lineas AS linea WHERE linea.OrigenPrecio=N'MANUAL' AND linea.PartidaTarifarioId IS NOT NULL AND NOT EXISTS
            (SELECT 1 FROM dbo.TarifarioPartida AS referencia INNER JOIN dbo.TarifarioVersion AS version ON version.VersionId=referencia.VersionId
             INNER JOIN dbo.Tarifario AS cabecera ON cabecera.TarifarioId=version.TarifarioId
             WHERE referencia.PartidaId=linea.PartidaTarifarioId AND (linea.MaterialId IS NULL OR referencia.MaterialId=linea.MaterialId) AND (cabecera.ClienteId IS NULL OR cabecera.ClienteId=@ClienteId)))
            THROW 51317,N'[HYT_VALIDACION] La referencia tarifaria no corresponde al material o cliente.',1;
        UPDATE #Lineas SET PrecioUnitario=CONVERT(DECIMAL(19,6),ROUND(
            CASE WHEN @TipoIGV=CodigoTipoIGVOrigen THEN PrecioOrigen WHEN @TipoIGV=N'CON_IGV' THEN PrecioOrigen*(1+@Tasa) ELSE PrecioOrigen/(1+@Tasa) END,2));
        UPDATE #Lineas SET Total=CONVERT(DECIMAL(19,2),ROUND(Cantidad*PrecioUnitario,2));
        UPDATE #Lineas SET BaseImponible=CASE WHEN @TipoIGV=N'CON_IGV' THEN CONVERT(DECIMAL(19,2),ROUND(Total/(1+@Tasa),2)) ELSE Total END;
        UPDATE #Lineas SET Impuesto=CASE WHEN @TipoIGV=N'CON_IGV' THEN Total-BaseImponible ELSE CONVERT(DECIMAL(19,2),ROUND(BaseImponible*@Tasa,2)) END;
        UPDATE #Lineas SET Total=BaseImponible+Impuesto;
        DECLARE @Subtotal DECIMAL(19,2),@Impuesto DECIMAL(19,2),@Total DECIMAL(19,2);
        IF EXISTS (SELECT 1 FROM #Lineas) AND NOT EXISTS (SELECT 1 FROM #Lineas AS linea WHERE linea.Total IS NULL)
            SELECT @Subtotal=SUM(linea.BaseImponible),@Impuesto=SUM(linea.Impuesto),@Total=SUM(linea.Total) FROM #Lineas AS linea;
        DECLARE @ClienteNombre NVARCHAR(200),@ClienteDocumento NVARCHAR(30),@ClienteDireccion NVARCHAR(600),@TiendaNombre NVARCHAR(200),@TiendaDireccion NVARCHAR(600),@TiendaCodigo NVARCHAR(40),@Empresa NVARCHAR(MAX);
        IF @EsNuevo=0 AND @ClienteAnterior=@ClienteId AND @TiendaAnterior=@TiendaId
            SELECT @ClienteNombre=r.ClienteNombre,@ClienteDocumento=r.ClienteDocumento,@TiendaNombre=r.TiendaNombre,@TiendaDireccion=r.TiendaDireccion,@TiendaCodigo=r.TiendaCodigo,@Empresa=r.EmpresaSnapshotJson
            FROM dbo.PresupuestoRevision AS r WHERE r.RevisionId=@RevisionOrigen;
        ELSE
            SELECT @ClienteNombre=CASE WHEN cliente.TipoEntidad=N'NATURAL' THEN CONCAT(cliente.Nombres,N' ',cliente.Apellidos) ELSE cliente.RazonSocial END,@ClienteDocumento=cliente.NumeroIdentificacion,
                @TiendaNombre=tienda.Nombre,@TiendaDireccion=CONCAT_WS(N' / ',NULLIF(tienda.Direccion,N''),(SELECT CONCAT_WS(N' / ',departamento.Nombre,provincia.Nombre,distrito.Nombre) FROM dbo.UbigeoDistritos AS distrito INNER JOIN dbo.UbigeoProvincias AS provincia ON provincia.CodigoProvincia=distrito.CodigoProvincia INNER JOIN dbo.UbigeoDepartamentos AS departamento ON departamento.CodigoDepartamento=distrito.CodigoDepartamento WHERE distrito.CodigoUbigeo=tienda.CodigoUbigeo)),@TiendaCodigo=tienda.Codigo
            FROM dbo.Cliente AS cliente INNER JOIN dbo.Tienda AS tienda ON tienda.ClienteId=cliente.ClienteId AND tienda.TiendaId=@TiendaId WHERE cliente.ClienteId=@ClienteId;
        SELECT @ClienteDireccion=CONCAT_WS(N' / ',NULLIF(cliente.DireccionFiscal,N''),(SELECT CONCAT_WS(N' / ',departamento.Nombre,provincia.Nombre,distrito.Nombre) FROM dbo.UbigeoDistritos AS distrito INNER JOIN dbo.UbigeoProvincias AS provincia ON provincia.CodigoProvincia=distrito.CodigoProvincia INNER JOIN dbo.UbigeoDepartamentos AS departamento ON departamento.CodigoDepartamento=distrito.CodigoDepartamento WHERE distrito.CodigoUbigeo=cliente.CodigoUbigeo))
        FROM dbo.Cliente AS cliente WHERE cliente.ClienteId=@ClienteId;
        IF @Empresa IS NULL OR @NuevaRevision=1
            SELECT @Empresa=(SELECT empresa.Ruc,empresa.RazonSocial,empresa.Direccion,empresa.Telefono,empresa.Correo,empresa.NombreFirmante,empresa.CargoFirmante FROM dbo.ConfiguracionHYT AS empresa WHERE empresa.Id=1 FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES);
        DECLARE @FirmaId BIGINT=TRY_CONVERT(BIGINT,JSON_VALUE(@Datos,N'$.Revision.FirmaId'));
        IF NULLIF(JSON_VALUE(@Datos,N'$.Revision.FirmaId'),N'') IS NOT NULL AND (@FirmaId IS NULL OR @FirmaId<=0)
            THROW 51305,N'[HYT_VALIDACION] Selecciona una firma disponible.',1;
        DECLARE @FirmaJson NVARCHAR(2000),@NombreFirma NVARCHAR(150);
        IF @FirmaId IS NULL AND @EsNuevo=0 AND NOT EXISTS(SELECT 1 FROM OPENJSON(@Datos,N'$.Revision') AS campo WHERE campo.[key]=N'FirmaId')
            SET @FirmaId=TRY_CONVERT(BIGINT,JSON_VALUE(@Empresa,N'$.FirmaId'));
        IF @FirmaId IS NULL AND @EsNuevo=1
            SELECT @FirmaId=firma.FirmaId FROM dbo.FirmaPresupuestoHYT AS firma WITH(HOLDLOCK) WHERE firma.Predeterminada=1 AND firma.Activo=1;
        IF @FirmaId IS NOT NULL
        BEGIN
            SELECT @FirmaJson=firma.ArchivoJson,@NombreFirma=firma.Nombre
            FROM dbo.FirmaPresupuestoHYT AS firma WITH(HOLDLOCK) WHERE firma.FirmaId=@FirmaId AND firma.Activo=1;
            IF @FirmaJson IS NULL THROW 51305,N'[HYT_VALIDACION] Selecciona una firma disponible.',1;
        END;
        SET @Empresa=JSON_MODIFY(COALESCE(@Empresa,N'{}'),N'$.FirmaSeleccionada',CONVERT(BIT,1));
        SET @Empresa=JSON_MODIFY(@Empresa,N'$.FirmaId',@FirmaId);
        SET @Empresa=JSON_MODIFY(@Empresa,N'$.NombreFirma',@NombreFirma);
        SET @Empresa=JSON_MODIFY(@Empresa,N'$.FirmaPresupuestoJson',JSON_QUERY(@FirmaJson));
        IF @TiendaCodigo IS NULL SELECT @TiendaCodigo=tienda.Codigo FROM dbo.Tienda AS tienda WHERE tienda.TiendaId=@TiendaId;
        IF @EsNuevo=1
        BEGIN
            DECLARE @NumeroInterno NVARCHAR(40);
            EXEC dbo.spu_ObtenerNumeroInterno @TipoRegistro=N'PRESUPUESTO',@NumeroInterno=@NumeroInterno OUTPUT;
            DECLARE @RegistroUtc DATETIME2(3) = SYSUTCDATETIME(),
                @Secuencia BIGINT, @NumeroPresupuesto NVARCHAR(40);
            UPDATE dbo.PresupuestoCorrelativoSerie
            SET @Secuencia = Ultimo = Ultimo + 1
            WHERE TipoAtencion = @Tipo AND Ultimo < 9223372036854775807;
            IF @@ROWCOUNT = 0
                THROW 51305, N'[HYT_VALIDACION] El correlativo de este tipo se agotó o no está inicializado.', 1;
            SET @NumeroPresupuesto = dbo.fn_Presupuesto_NumeroSerie(@Tipo,@Secuencia);
            INSERT INTO dbo.Presupuesto (NumeroInterno,NumeroPresupuesto,FechaRegistro,ClienteId,TiendaId,TipoAtencion,Descripcion,FechaSolicitud,UsuarioRegistro)
            VALUES (@NumeroInterno,@NumeroPresupuesto,@RegistroUtc,@ClienteId,@TiendaId,@Tipo,@Descripcion,@FechaSolicitud,@UsuarioId);
            SET @PresupuestoId=CONVERT(BIGINT,SCOPE_IDENTITY());
        END
        ELSE UPDATE dbo.Presupuesto SET ClienteId=@ClienteId,TiendaId=@TiendaId,TipoAtencion=@Tipo,Descripcion=@Descripcion,FechaSolicitud=@FechaSolicitud,
            FechaActualizacion=SYSUTCDATETIME(),UsuarioActualizacion=@UsuarioId WHERE PresupuestoId=@PresupuestoId;
        IF @EsNuevo=1 OR @NuevaRevision=1
        BEGIN
            SELECT @NumeroRevision=COALESCE(MAX(r.NumeroRevision),0)+1 FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=@PresupuestoId;
            INSERT INTO dbo.PresupuestoRevision (PresupuestoId,NumeroRevision,FechaEmision,ClienteNombre,ClienteDocumento,ClienteDireccion,TiendaNombre,TiendaDireccion,CodigoMoneda,CodigoTipoIGV,FechaDesdeTasaIGV,TasaIGVAplicada,UsuarioRegistro)
            VALUES (@PresupuestoId,@NumeroRevision,@Emision,@ClienteNombre,@ClienteDocumento,@ClienteDireccion,@TiendaNombre,@TiendaDireccion,@Moneda,@TipoIGV,@DesdeTasa,@Tasa,@UsuarioId);
            SET @RevisionId=CONVERT(BIGINT,SCOPE_IDENTITY());
        END;
        UPDATE dbo.PresupuestoRevision SET FechaEmision=@Emision,ClienteNombre=@ClienteNombre,ClienteDocumento=@ClienteDocumento,ClienteDireccion=@ClienteDireccion,TiendaNombre=@TiendaNombre,TiendaDireccion=@TiendaDireccion,TiendaCodigo=@TiendaCodigo,
            NumeroCotizacionCliente=(SELECT p.NumeroPresupuesto FROM dbo.Presupuesto AS p WHERE p.PresupuestoId=@PresupuestoId),FechaEjecucion=@FechaEjecucion,Trimestre=JSON_VALUE(@Datos,N'$.Revision.Trimestre'),
            VigenciaTexto=JSON_VALUE(@Datos,N'$.Revision.VigenciaTexto'),CodigoSAPProveedor=JSON_VALUE(@Datos,N'$.Revision.CodigoSAPProveedor'),ContratoMarco=JSON_VALUE(@Datos,N'$.Revision.ContratoMarco'),Especialidad=JSON_VALUE(@Datos,N'$.Revision.Especialidad'),
            Coordinador=JSON_VALUE(@Datos,N'$.Revision.Coordinador'),Encargado=JSON_VALUE(@Datos,N'$.Revision.Encargado'),Consideraciones=(SELECT dato.value FROM OPENJSON(@Datos,N'$.Revision') AS dato WHERE dato.[key]=N'Consideraciones'),
            Firmante=JSON_VALUE(@Datos,N'$.Revision.Firmante'),CargoFirmante=JSON_VALUE(@Datos,N'$.Revision.CargoFirmante'),ZonaTexto=JSON_VALUE(@Datos,N'$.Revision.ZonaTexto'),EmpresaSnapshotJson=@Empresa,DescripcionTrabajo=@Descripcion,TipoFormato=@Formato,
            CodigoMoneda=@Moneda,SimboloMoneda=(SELECT moneda.Simbolo FROM dbo.Moneda AS moneda WHERE moneda.Codigo=@Moneda),CodigoTipoIGV=@TipoIGV,FechaDesdeTasaIGV=@DesdeTasa,TasaIGVAplicada=@Tasa,Subtotal=@Subtotal,Impuesto=@Impuesto,Total=@Total,
            FechaActualizacion=CASE WHEN @EsNuevo=0 AND @NuevaRevision=0 THEN SYSUTCDATETIME() ELSE NULL END,UsuarioActualizacion=CASE WHEN @EsNuevo=0 AND @NuevaRevision=0 THEN @UsuarioId ELSE NULL END
        WHERE RevisionId=@RevisionId;
        DELETE FROM dbo.PresupuestoPartida WHERE RevisionId=@RevisionId;
        INSERT INTO dbo.PresupuestoPartida (RevisionId,NumeroLinea,Grupo,MaterialId,PartidaTarifarioId,Posicion,CodigoInterno,CodigoMaterialSAP,CentroSAPFICO,NumeroNecesidad,TipoServicio,Descripcion,Unidad,Cantidad,
            PrecioOrigen,CodigoMonedaOrigen,CodigoTipoIGVOrigen,PrecioUnitario,BaseImponible,Impuesto,Total,ZonasTexto,OrigenPrecio,MotivoPrecioManual)
        SELECT @RevisionId,linea.NumeroLinea,linea.Grupo,linea.MaterialId,linea.PartidaTarifarioId,linea.Posicion,linea.CodigoInterno,linea.CodigoMaterialSAP,linea.CentroSAPFICO,linea.NumeroNecesidad,linea.TipoServicio,linea.Descripcion,linea.Unidad,linea.Cantidad,
            linea.PrecioOrigen,linea.CodigoMonedaOrigen,linea.CodigoTipoIGVOrigen,linea.PrecioUnitario,linea.BaseImponible,linea.Impuesto,linea.Total,linea.ZonasTexto,linea.OrigenPrecio,linea.MotivoPrecioManual FROM #Lineas AS linea;
        DECLARE @Posterior NVARCHAR(MAX),@PartidasNuevas NVARCHAR(MAX),@Cambios NVARCHAR(MAX);
        SELECT @Posterior=(SELECT r.RevisionId,r.NumeroRevision,r.FechaEmision,r.NumeroCotizacionCliente,r.ClienteNombre,r.ClienteDocumento,r.ClienteDireccion,r.TiendaNombre,r.TiendaDireccion,r.FechaEjecucion,r.Trimestre,r.VigenciaTexto,
            r.CodigoSAPProveedor,r.ContratoMarco,r.Especialidad,r.Coordinador,r.Encargado,r.Consideraciones,r.Firmante,r.CargoFirmante,r.CodigoMoneda,r.CodigoTipoIGV,r.FechaDesdeTasaIGV,r.TasaIGVAplicada,r.Subtotal,r.Impuesto,r.Total,r.ZonaTexto,r.EmpresaSnapshotJson,r.DescripcionTrabajo,r.SimboloMoneda,r.TiendaCodigo,r.TipoFormato,r.Estado
            FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES) FROM dbo.PresupuestoRevision AS r WHERE r.RevisionId=@RevisionId;
        SELECT @PartidasNuevas=(SELECT p.NumeroLinea,p.Grupo,p.MaterialId,p.PartidaTarifarioId,p.Posicion,p.CodigoInterno,p.CodigoMaterialSAP,p.CentroSAPFICO,p.NumeroNecesidad,p.TipoServicio,p.Descripcion,p.Unidad,p.Cantidad,
            p.PrecioOrigen,p.CodigoMonedaOrigen,p.CodigoTipoIGVOrigen,p.PrecioUnitario,p.BaseImponible,p.Impuesto,p.Total,p.ZonasTexto,p.OrigenPrecio,p.MotivoPrecioManual FROM dbo.PresupuestoPartida AS p WHERE p.RevisionId=@RevisionId ORDER BY p.NumeroLinea FOR JSON PATH,INCLUDE_NULL_VALUES);
        SET @Cambios=(SELECT @RevisionOrigen AS RevisionOrigen,JSON_QUERY(@AnteriorRevision) AS Anterior,JSON_QUERY(@AnteriorPartidas) AS PartidasAnteriores,JSON_QUERY(@Posterior) AS Nuevo,JSON_QUERY(@PartidasNuevas) AS PartidasNuevas FOR JSON PATH,WITHOUT_ARRAY_WRAPPER);
        SET @Registro=CONVERT(NVARCHAR(100),@RevisionId);
        SET @Accion=CASE WHEN @EsNuevo=1 THEN N'CREAR' WHEN @NuevaRevision=1 THEN N'NUEVA_REVISION' ELSE N'ACTUALIZAR' END;
        DECLARE @EstadoGuardado NVARCHAR(20)=CASE WHEN @EsNuevo=1 OR @NuevaRevision=1 THEN N'BORRADOR' ELSE @Estado END;
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@CorrelacionId,N'PresupuestoRevision',@Registro,@Accion,@Estado,@EstadoGuardado,NULL,NULL,@Cambios;
        SET @Registro=CONVERT(NVARCHAR(100),@PresupuestoId);
        SET @Cambios=(SELECT JSON_QUERY(@Anterior) AS Anterior,@ClienteId AS ClienteId,@TiendaId AS TiendaId,@Tipo AS TipoAtencion,@Descripcion AS Descripcion,@FechaSolicitud AS FechaSolicitud,@RevisionId AS RevisionId FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@CorrelacionId,N'Presupuesto',@Registro,@Accion,NULL,NULL,NULL,NULL,@Cambios;
        DECLARE @MotivoEjecucionAutomatica NVARCHAR(1000)=N'Registro automático al guardar la cotización de emergencia.';
        IF @Tipo=N'EMERGENCIA' AND @FechaEjecucion IS NOT NULL
            AND NOT EXISTS (SELECT 1 FROM dbo.Ejecucion AS ejecucion WHERE ejecucion.PresupuestoId=@PresupuestoId)
        BEGIN
            DECLARE @ResponsableEjecucion NVARCHAR(150)=NULLIF(TRIM(JSON_VALUE(@Datos,N'$.Revision.Encargado')),N'');
            INSERT INTO dbo.Ejecucion
                (PresupuestoId,Responsable,FechaInicioReal,FechaTerminoReal,Descripcion,Estado,UsuarioRegistro)
            VALUES
                (@PresupuestoId,@ResponsableEjecucion,@FechaEjecucion,@FechaEjecucion,@Descripcion,N'TERMINADA',@UsuarioId);

            DECLARE @RegistroEjecucion NVARCHAR(100)=CONVERT(NVARCHAR(100),SCOPE_IDENTITY());
            DECLARE @CambiosEjecucion NVARCHAR(MAX)=(SELECT @RevisionId AS RevisionId,@ResponsableEjecucion AS Responsable,
                @FechaEjecucion AS FechaInicioReal,@FechaEjecucion AS FechaTerminoReal,@Descripcion AS Descripcion
                FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES);
            EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@CorrelacionId,N'Ejecucion',@RegistroEjecucion,N'CREAR',
                NULL,N'TERMINADA',NULL,@MotivoEjecucionAutomatica,@CambiosEjecucion;
        END
        ELSE IF @Tipo=N'EMERGENCIA' AND @FechaEjecucion IS NOT NULL
            AND @FechaEjecucion IS DISTINCT FROM TRY_CONVERT(DATE,JSON_VALUE(@AnteriorRevision,N'$.FechaEjecucion'),23)
        BEGIN
            DECLARE @EjecucionCorregidaId BIGINT,@InicioAnterior DATETIME2(3),@TerminoAnterior DATETIME2(3);
            SELECT @EjecucionCorregidaId=ejecucion.EjecucionId,
                @InicioAnterior=ejecucion.FechaInicioReal,@TerminoAnterior=ejecucion.FechaTerminoReal
            FROM dbo.Ejecucion AS ejecucion WITH (UPDLOCK,HOLDLOCK)
            WHERE ejecucion.PresupuestoId=@PresupuestoId AND ejecucion.Estado=N'TERMINADA'
                AND (ejecucion.FechaInicioReal IS DISTINCT FROM @FechaEjecucion OR ejecucion.FechaTerminoReal IS DISTINCT FROM @FechaEjecucion)
                AND EXISTS (
                    SELECT 1 FROM dbo.EventoAuditoria AS evento
                    WHERE evento.Entidad=N'Ejecucion' AND evento.RegistroId=CONVERT(NVARCHAR(100),ejecucion.EjecucionId)
                        AND evento.Accion=N'CREAR' AND evento.Motivo=@MotivoEjecucionAutomatica
                );

            IF @EjecucionCorregidaId IS NOT NULL
            BEGIN
                UPDATE dbo.Ejecucion
                SET FechaInicioReal=@FechaEjecucion,FechaTerminoReal=@FechaEjecucion,
                    FechaActualizacion=SYSUTCDATETIME(),UsuarioActualizacion=@UsuarioId
                WHERE EjecucionId=@EjecucionCorregidaId;

                DECLARE @RegistroCorregido NVARCHAR(100)=CONVERT(NVARCHAR(100),@EjecucionCorregidaId);
                DECLARE @CambiosCorreccion NVARCHAR(MAX)=(SELECT @RevisionId AS RevisionId,
                    JSON_QUERY((SELECT @InicioAnterior AS FechaInicioReal,@TerminoAnterior AS FechaTerminoReal
                        FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES)) AS Anterior,
                    JSON_QUERY((SELECT @FechaEjecucion AS FechaInicioReal,@FechaEjecucion AS FechaTerminoReal
                        FOR JSON PATH,WITHOUT_ARRAY_WRAPPER)) AS Nuevo
                    FOR JSON PATH,WITHOUT_ARRAY_WRAPPER);
                EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@CorrelacionId,N'Ejecucion',@RegistroCorregido,N'ACTUALIZAR',
                    N'TERMINADA',N'TERMINADA',NULL,N'Corrección de fecha desde la cotización de emergencia.',@CambiosCorreccion;
            END;
        END;
        DROP TABLE #Lineas;
        COMMIT TRANSACTION;
        SELECT p.PresupuestoId,r.RevisionId,p.NumeroPresupuesto AS NumeroInterno,r.NumeroRevision,p.VersionFila AS VersionPresupuesto,r.VersionFila AS VersionRevision
        FROM dbo.Presupuesto AS p INNER JOIN dbo.PresupuestoRevision AS r ON r.PresupuestoId=p.PresupuestoId AND r.RevisionId=@RevisionId WHERE p.PresupuestoId=@PresupuestoId;
    END TRY
    BEGIN CATCH
        IF @Propia=1 AND XACT_STATE()<>0 ROLLBACK TRANSACTION;
        IF OBJECT_ID(N'tempdb..#Lineas') IS NOT NULL DROP TABLE #Lineas;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_Presupuesto_CambiarEstado.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Excluye los presupuestos eliminados y permite ambos cambios de estado con observación opcional.
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Impide marcar No Ganada cuando el presupuesto tiene guia.
-- Firma: FRANCO LARA | Create date: 09/12/2026 | Registra el envío sin aprobar el presupuesto por una guía previa.
-- Firma: FRANCO LARA | Create date: 04/12/2026 | Registra el envío y la aceptación automática si el expediente ya tiene guía vigente.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Exige fecha y observación para Enviada desde Registrado y No Ganada desde Enviada. Guarda y audita la hora indicada de envío.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Transiciones auditadas y regularización de emergencia con OC sin modificar contenido.
-- =============================================
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   06/11/2026
-- Description:   Retira VENCIDO; reenvío de observado y motivo en observación, rechazo o cancelación. Guía sin flujo de estados.
-- =============================================
-- Firma: FRANCO LARA | Create date: 07/11/2026 | Comprueba el permiso específico del perfil antes de realizar la acción.
USE [SistemaWebHYT];
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
CREATE OR ALTER PROCEDURE dbo.spu_Presupuesto_CambiarEstado
    @UsuarioId NVARCHAR(128),@CorrelacionId UNIQUEIDENTIFIER,@PresupuestoId BIGINT,@RevisionId BIGINT,
    @VersionOriginal BINARY(8),@VersionPresupuesto BINARY(8),@NuevoEstado NVARCHAR(20),
    @FechaEvento DATE,@Responsable NVARCHAR(150),@Motivo NVARCHAR(2000)=NULL,@HoraEnvio TIME(0)=NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT=0;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,N'PRESUPUESTOS.CAMBIAR_ESTADO') = 0
            THROW 51700,N'[HYT_PERMISO] No tiene permiso para esta acción.',1;
        IF @@TRANCOUNT<>0 THROW 51302,N'[HYT_VALIDACION] La operación administra su transacción.',1;
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario
            INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'PRESUPUESTOS.EDITAR')
            THROW 51300,N'[HYT_PERMISO] No tiene permiso para cambiar el estado.',1;
        IF @FechaEvento IS NULL OR NULLIF(LTRIM(RTRIM(@Responsable)),N'') IS NULL OR @NuevoEstado IS NULL
            THROW 51318,N'[HYT_VALIDACION] Indica fecha y responsable de la acción.',1;
        SET @Motivo=NULLIF(TRIM(NCHAR(9)+NCHAR(10)+NCHAR(13)+N' ' FROM @Motivo),N'');
        BEGIN TRANSACTION;
        SET @Propia=1;
        IF NOT EXISTS (SELECT 1 FROM dbo.Presupuesto AS p WITH (UPDLOCK,HOLDLOCK) WHERE p.PresupuestoId=@PresupuestoId AND p.FechaEliminacion IS NULL AND p.VersionFila=@VersionPresupuesto)
            THROW 51309,N'[HYT_CONCURRENCIA] El presupuesto cambió. Vuelve a consultarlo.',1;
        DECLARE @Estado NVARCHAR(20),@Empresa NVARCHAR(MAX),@Moneda NVARCHAR(3),@Total DECIMAL(19,2),@FechaEnvio DATE,@EstadoComercial NVARCHAR(20);
        SELECT @Estado=r.Estado,@FechaEnvio=r.FechaEnvio,@Empresa=r.EmpresaSnapshotJson,@Moneda=r.CodigoMoneda,@Total=r.Total
        FROM dbo.PresupuestoRevision AS r WITH (UPDLOCK,HOLDLOCK)
        WHERE r.RevisionId=@RevisionId AND r.PresupuestoId=@PresupuestoId AND r.VersionFila=@VersionOriginal;
        IF @Estado IS NULL THROW 51309,N'[HYT_CONCURRENCIA] La revisión cambió o no pertenece al presupuesto.',1;
        IF EXISTS (SELECT 1 FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=@PresupuestoId AND r.NumeroRevision>(SELECT origen.NumeroRevision FROM dbo.PresupuestoRevision AS origen WHERE origen.RevisionId=@RevisionId))
            THROW 51319,N'[HYT_VALIDACION] Solo se cambia el estado de la última revisión.',1;
        SELECT @EstadoComercial=flujo.Estado FROM dbo.fn_Presupuesto_Estado(@PresupuestoId,@Estado,@FechaEnvio) AS flujo;
        IF NOT ((@EstadoComercial=N'BORRADOR' AND @NuevoEstado=N'ENVIADO')
            OR (@EstadoComercial=N'ENVIADO' AND @NuevoEstado=N'CANCELADO'))
            THROW 51319,N'[HYT_VALIDACION] Solo puedes marcar Enviada desde Registrado o No Ganada desde Enviada.',1;
        IF @NuevoEstado=N'CANCELADO' AND EXISTS (
            SELECT 1 FROM dbo.GuiaConformidad AS guia WHERE guia.PresupuestoId=@PresupuestoId
        )
            THROW 51319,N'[HYT_VALIDACION] El presupuesto ya tiene una guía y no se puede marcar como No Ganada.',1;
        IF @NuevoEstado=N'ENVIADO'
        BEGIN
            IF @Total IS NULL OR NOT EXISTS (SELECT 1 FROM dbo.PresupuestoPartida AS linea WHERE linea.RevisionId=@RevisionId)
                OR EXISTS (SELECT 1 FROM dbo.PresupuestoPartida AS linea WHERE linea.RevisionId=@RevisionId AND (linea.Total IS NULL OR linea.PrecioUnitario IS NULL OR linea.CodigoMonedaOrigen<>@Moneda))
                THROW 51321,N'[HYT_VALIDACION] Completa las partidas y los precios en la moneda elegida antes de enviar.',1;
            IF ISJSON(@Empresa)<>1 OR @Empresa IS NULL OR NULLIF(JSON_VALUE(@Empresa,N'$.Ruc'),N'') IS NULL OR NULLIF(JSON_VALUE(@Empresa,N'$.RazonSocial'),N'') IS NULL
                THROW 51321,N'[HYT_VALIDACION] Configura los datos de HYT y vuelve a guardar el borrador antes de enviar.',1;
        END;
        IF @NuevoEstado<>N'ENVIADO' SET @HoraEnvio=NULL;
        UPDATE dbo.PresupuestoRevision SET Estado=@NuevoEstado,
            FechaEnvio=CASE WHEN @NuevoEstado=N'ENVIADO' THEN @FechaEvento ELSE FechaEnvio END,
            HoraEnvio=CASE WHEN @NuevoEstado=N'ENVIADO' THEN @HoraEnvio ELSE HoraEnvio END,
            FechaActualizacion=SYSUTCDATETIME(),UsuarioActualizacion=@UsuarioId WHERE RevisionId=@RevisionId;
        UPDATE dbo.Presupuesto SET FechaActualizacion=SYSUTCDATETIME(),UsuarioActualizacion=@UsuarioId WHERE PresupuestoId=@PresupuestoId;
        DECLARE @Registro NVARCHAR(100)=CONVERT(NVARCHAR(100),@RevisionId),@FechaReal DATETIME2(3)=CONVERT(DATETIME2(3),@FechaEvento),
            @MotivoAudit NVARCHAR(1000)=LEFT(@Motivo,1000),@Detalle NVARCHAR(MAX);
        SET @Detalle=(SELECT @EstadoComercial AS EstadoAnterior,@NuevoEstado AS EstadoNuevo,@FechaEvento AS FechaEvento,@HoraEnvio AS HoraEnvio,@Responsable AS Responsable,@Motivo AS Observacion FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@CorrelacionId,N'PresupuestoRevision',@Registro,N'CAMBIAR_ESTADO',@EstadoComercial,@NuevoEstado,@FechaReal,@MotivoAudit,@Detalle;
        COMMIT TRANSACTION;
        SELECT p.PresupuestoId,r.RevisionId,p.VersionFila AS VersionPresupuesto,r.VersionFila AS VersionRevision,r.Estado
        FROM dbo.Presupuesto AS p INNER JOIN dbo.PresupuestoRevision AS r ON r.PresupuestoId=p.PresupuestoId AND r.RevisionId=@RevisionId WHERE p.PresupuestoId=@PresupuestoId;
    END TRY
    BEGIN CATCH
        IF @Propia=1 AND XACT_STATE()<>0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_Presupuesto_FirmaGuardar.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Excluye los presupuestos eliminados.
-- Firma: FRANCO LARA | Create date: 17/11/2026 | Permite elegir una firma activa para reimprimir una revisión existente, conservando los datos del presupuesto.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_Presupuesto_FirmaGuardar
    @UsuarioId NVARCHAR(128),@PresupuestoId BIGINT,@RevisionId BIGINT,@Version BINARY(8),@FirmaId BIGINT
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,N'PRESUPUESTOS.CONSULTAR')=0 OR dbo.fn_HYTPermiso(@UsuarioId,N'PRESUPUESTOS.MODIFICAR')=0
            THROW 51300,N'[HYT_PERMISO] No tiene permiso para elegir la firma.',1;
        BEGIN TRANSACTION;
        DECLARE @Archivo NVARCHAR(2000),@Nombre NVARCHAR(150),@Empresa NVARCHAR(MAX),@Anterior NVARCHAR(MAX);
        SELECT @Archivo=firma.ArchivoJson,@Nombre=firma.Nombre FROM dbo.FirmaPresupuestoHYT AS firma WITH(HOLDLOCK)
            WHERE firma.FirmaId=@FirmaId AND firma.Activo=1;
        IF @Archivo IS NULL THROW 51305,N'[HYT_VALIDACION] Selecciona una firma activa.',1;
        SELECT @Empresa=revision.EmpresaSnapshotJson FROM dbo.PresupuestoRevision AS revision WITH(UPDLOCK,HOLDLOCK)
            INNER JOIN dbo.Presupuesto AS p WITH (HOLDLOCK) ON p.PresupuestoId=revision.PresupuestoId AND p.FechaEliminacion IS NULL
            WHERE revision.PresupuestoId=@PresupuestoId AND revision.RevisionId=@RevisionId AND revision.VersionFila=@Version;
        IF @@ROWCOUNT=0 THROW 51309,N'[HYT_CONCURRENCIA] El presupuesto cambió. Vuelve a abrirlo.',1;
        SET @Anterior=@Empresa;
        SET @Empresa=JSON_MODIFY(COALESCE(@Empresa,N'{}'),N'$.FirmaSeleccionada',CONVERT(BIT,1));
        SET @Empresa=JSON_MODIFY(@Empresa,N'$.FirmaId',@FirmaId);
        SET @Empresa=JSON_MODIFY(@Empresa,N'$.NombreFirma',@Nombre);
        SET @Empresa=JSON_MODIFY(@Empresa,N'$.FirmaPresupuestoJson',JSON_QUERY(@Archivo));
        UPDATE dbo.PresupuestoRevision SET EmpresaSnapshotJson=@Empresa,FechaActualizacion=SYSUTCDATETIME(),UsuarioActualizacion=@UsuarioId
            WHERE RevisionId=@RevisionId;
        DECLARE @Operacion UNIQUEIDENTIFIER=NEWID(),@Registro NVARCHAR(100)=CONVERT(NVARCHAR(100),@RevisionId);
        DECLARE @Cambios NVARCHAR(MAX)=(SELECT JSON_QUERY(@Anterior) AS Anterior,JSON_QUERY(@Empresa) AS Nuevo FOR JSON PATH,WITHOUT_ARRAY_WRAPPER);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@Operacion,N'PresupuestoRevision',@Registro,N'CAMBIAR_FIRMA',@CambiosJson=@Cambios;
        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF XACT_STATE()<>0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR(@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO
GRANT EXECUTE ON OBJECT::dbo.spu_Presupuesto_FirmaGuardar TO hyt_app_executor;
GO

-- Fuente: StoreProcedure/spu_Presupuesto_Listar.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Excluye los presupuestos eliminados.
-- Firma: FRANCO LARA | Create date: 12/12/2026 | Devuelve el FICO del maestro junto al nombre de tienda de la revisión.
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Aplica filtros exactos por identificador de cliente y tienda antes de paginar y totalizar.
-- Firma: FRANCO LARA | Create date: 09/12/2026 | Devuelve la fecha de emisión de la última revisión en el listado.
-- Firma: FRANCO LARA | Create date: 08/12/2026 | Busca presupuestos por el numero de guia asociado y devuelve la fecha real de termino de la ejecucion.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Usa el estado comercial para filtros y totales y devuelve la fecha de envío. Devuelve la hora de envío disponible por revisión. Muestra también el comprobante de la referencia manual vigente de la OC. Devuelve la marca de ejecución terminada.
-- Firma: FRANCO LARA | Create date: 17/11/2026 | Para presupuestos con OC, lee el comprobante de la referencia vigente.
-- Firma: FRANCO LARA | Create date: 10/11/2026 | Incluye la descripción de las partidas de la última revisión en la búsqueda y la facturación por comprobante vinculado.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Lista presupuestos por búsqueda y rango UTC; última revisión, OC y guía, veinte por página.
-- =============================================
-- Firma: FRANCO LARA | Create date: 05/11/2026 | Filtros cliente y tienda conservados desde dashboard.
-- Firma: FRANCO LARA | Create date: 06/11/2026 | Numeración visible del presupuesto por año/mes de registro en Lima y correlativo mensual; incluye EjecucionId para identificar documentos registrados en las acciones. Filtros tipo/pendientes y KPI por estado del conjunto completo.
-- Firma: FRANCO LARA | Create date: 11/11/2026 | Agrega referencias de comprobantes del presupuesto con permiso de facturación.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_Presupuesto_Listar
    @UsuarioId NVARCHAR(128),@Desde DATETIME2(3),@HastaExclusiva DATETIME2(3),
    @Pagina INT=1,@Busqueda NVARCHAR(200)=NULL,@Estado NVARCHAR(20)=NULL,@Cliente NVARCHAR(200)=NULL,@Tienda NVARCHAR(200)=NULL,@TipoAtencion NVARCHAR(20)=NULL,@PendienteGuia BIT=0,@PendienteOC BIT=0,
    @ClienteId BIGINT=NULL,@TiendaId BIGINT=NULL
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario
            INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'PRESUPUESTOS.CONSULTAR')
            THROW 51300,N'[HYT_PERMISO] No tiene permiso para esta operación.',1;
        IF @Pagina<1 OR @Pagina>100000000 OR @Desde IS NULL OR @HastaExclusiva IS NULL OR @HastaExclusiva<=@Desde
            THROW 51301,N'[HYT_VALIDACION] Revisa página y rango de fechas.',1;
        IF @TipoAtencion IS NOT NULL AND @TipoAtencion NOT IN(N'INVITACION',N'EMERGENCIA') THROW 51301,N'[HYT_VALIDACION] Tipo de atención no válido.',1;
        SET @Busqueda=NULLIF(LTRIM(RTRIM(@Busqueda)),N'');
        DECLARE @Patron NVARCHAR(410)=N'%' + REPLACE(REPLACE(REPLACE(REPLACE(@Busqueda,N'~',N'~~'),N'%',N'~%'),N'_',N'~_'),N'[',N'~[') + N'%';
        SELECT p.PresupuestoId,p.NumeroPresupuesto AS NumeroInterno,p.Descripcion,p.TipoAtencion,p.ClienteId,p.TiendaId,
            revision.RevisionId,revision.NumeroRevision,revision.FechaEmision,revision.ClienteNombre,revision.TiendaNombre,tienda.CentroSAPFICO AS TiendaCentroSAPFICO,flujo.Estado,
            revision.CodigoMoneda,revision.Subtotal,revision.Impuesto,revision.Total,CASE WHEN flujo.Estado IN (N'APROBADO',N'LISTA_FACTURAR',N'FACTURADA') THEN revision.FechaAprobacion END AS FechaAprobacion,revision.FechaEnvio,revision.HoraEnvio,
            p.FechaRegistro,creador.Nombres AS UsuarioRegistro,p.FechaActualizacion,editor.Nombres AS UsuarioActualizacion,
            oc.OrdenCompraId,oc.NumeroOCCliente,oc.Estado AS EstadoOC,oc.RevisionId AS RevisionOC,guia.GuiaId,guia.NumeroActa,guia.Estado AS EstadoGuia,ejecucion.EjecucionId,
            CONVERT(BIT,CASE WHEN ejecucion.Estado<>N'CANCELADA' AND (ejecucion.FechaTerminoReal IS NOT NULL OR ejecucion.Estado=N'TERMINADA') THEN 1 ELSE 0 END) AS EjecucionTerminada,
            CONVERT(DATE,ejecucion.FechaTerminoReal) AS FechaTerminoEjecucion,
            CONVERT(BIT,CASE WHEN dbo.fn_HYTPermiso(@UsuarioId,N'FACTURADO.CONSULTAR')=1 AND flujo.Estado=N'FACTURADA' THEN 1 ELSE 0 END) AS Facturado,
            (SELECT COUNT_BIG(1) FROM dbo.GuiaArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId AND archivo.Retirado=0 WHERE vinculo.GuiaId=guia.GuiaId) AS AdjuntosGuia
        INTO #Pagina FROM dbo.Presupuesto AS p
        OUTER APPLY (SELECT TOP (1) r.RevisionId,r.NumeroRevision,r.FechaEmision,r.ClienteNombre,r.TiendaNombre,r.Estado,r.CodigoMoneda,r.Subtotal,r.Impuesto,r.Total,r.FechaAprobacion,r.FechaEnvio,r.HoraEnvio,r.FechaActualizacion,r.UsuarioActualizacion
            FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=p.PresupuestoId ORDER BY r.NumeroRevision DESC) AS revision
        CROSS APPLY dbo.fn_Presupuesto_Estado(p.PresupuestoId,revision.Estado,revision.FechaEnvio) AS flujo
        LEFT JOIN dbo.Tienda AS tienda ON tienda.TiendaId=p.TiendaId
        INNER JOIN dbo.AspNetUsers AS creador ON creador.Id=p.UsuarioRegistro
        LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id=p.UsuarioActualizacion
        LEFT JOIN dbo.OrdenCompraCliente AS oc ON oc.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.GuiaConformidad AS guia ON guia.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.Ejecucion AS ejecucion ON ejecucion.PresupuestoId=p.PresupuestoId
        WHERE p.FechaEliminacion IS NULL AND p.FechaRegistro>=@Desde AND p.FechaRegistro<@HastaExclusiva AND (@TipoAtencion IS NULL OR p.TipoAtencion=@TipoAtencion) AND (@PendienteGuia=0 OR guia.GuiaId IS NULL) AND (@PendienteOC=0 OR oc.OrdenCompraId IS NULL)
          AND (@ClienteId IS NULL OR p.ClienteId=@ClienteId) AND (@TiendaId IS NULL OR p.TiendaId=@TiendaId)
          AND (@Cliente IS NULL OR revision.ClienteNombre LIKE N'%'+@Cliente+N'%') AND (@Tienda IS NULL OR revision.TiendaNombre LIKE N'%'+@Tienda+N'%')
            AND (@Busqueda IS NULL OR p.NumeroPresupuesto LIKE @Patron ESCAPE N'~' OR p.Descripcion LIKE @Patron ESCAPE N'~' OR revision.ClienteNombre LIKE @Patron ESCAPE N'~' OR revision.TiendaNombre LIKE @Patron ESCAPE N'~'
                OR guia.NumeroActa LIKE @Patron ESCAPE N'~'
                OR EXISTS (SELECT 1 FROM dbo.PresupuestoPartida AS partida
                    WHERE partida.RevisionId=revision.RevisionId AND partida.Descripcion LIKE @Patron ESCAPE N'~'));
        SELECT pagina.PresupuestoId,pagina.NumeroInterno,pagina.Descripcion,pagina.TipoAtencion,pagina.ClienteId,pagina.TiendaId,
            pagina.RevisionId,pagina.NumeroRevision,pagina.ClienteNombre,pagina.TiendaNombre,pagina.Estado,pagina.CodigoMoneda,pagina.Subtotal,pagina.Impuesto,pagina.Total,pagina.FechaAprobacion,
            pagina.FechaRegistro,pagina.UsuarioRegistro,pagina.FechaActualizacion,pagina.UsuarioActualizacion,pagina.OrdenCompraId,pagina.NumeroOCCliente,pagina.GuiaId,pagina.NumeroActa,pagina.EstadoGuia,pagina.AdjuntosGuia,pagina.EjecucionId,pagina.Facturado,
            CASE WHEN pagina.Facturado=1 THEN (
                SELECT STRING_AGG(CONVERT(NVARCHAR(MAX), comprobantes.Numero),N', ') WITHIN GROUP (ORDER BY comprobantes.Numero)
                FROM (
                    SELECT CONCAT(factura.Serie,N'-',factura.Numero) AS Numero
                    FROM dbo.ComprobanteHYTPresupuesto AS vinculo
                    CROSS APPLY dbo.fn_ComprobanteHYT_FacturaVigente(vinculo.ComprobanteId) AS factura
                    WHERE vinculo.PresupuestoId=pagina.PresupuestoId
                    UNION
                    SELECT CONCAT(factura.Serie,N'-',factura.Numero)
                    FROM dbo.ComprobanteHYT AS documento
                    CROSS APPLY dbo.fn_ComprobanteHYT_FacturaVigente(documento.ComprobanteId) AS factura
                    WHERE documento.OrdenCompraId=pagina.OrdenCompraId
                    UNION
                    SELECT CONCAT(referencia.Serie,N'-',referencia.NumeroDocumento)
                    FROM dbo.ReferenciaComprobanteExterno AS referencia
                    WHERE referencia.OrdenCompraId=pagina.OrdenCompraId AND referencia.Vigente=1 AND referencia.ComprobanteId IS NULL
                ) AS comprobantes
            ) END AS Comprobantes,pagina.FechaEnvio,pagina.HoraEnvio,pagina.EjecucionTerminada,pagina.FechaTerminoEjecucion,pagina.FechaEmision,pagina.TiendaCentroSAPFICO
        FROM #Pagina AS pagina WHERE (@Estado IS NULL OR pagina.Estado=@Estado) ORDER BY pagina.FechaRegistro DESC,pagina.PresupuestoId DESC OFFSET (CONVERT(BIGINT,@Pagina)-1)*20 ROWS FETCH NEXT 20 ROWS ONLY;
        SELECT COUNT_BIG(1) AS Total FROM #Pagina AS pagina WHERE (@Estado IS NULL OR pagina.Estado=@Estado);
        SELECT pagina.Estado,COUNT_BIG(1) AS Cantidad FROM #Pagina AS pagina GROUP BY pagina.Estado;
        DROP TABLE #Pagina;
    END TRY
    BEGIN CATCH
        IF OBJECT_ID(N'tempdb..#Pagina') IS NOT NULL DROP TABLE #Pagina;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_Presupuesto_Obtener.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Expone las opciones de corrección de la revisión vigente.
-- Firma: FRANCO LARA | Create date: 03/12/2026 | Expone el FICO de la tienda para titular documentos y recupera el tipo de formato de la revisión.
-- Firma: FRANCO LARA | Create date: 17/11/2026 | Consulta la vigencia del comprobante emitido para presupuestos con OC.
-- Firma: FRANCO LARA | Create date: 10/11/2026 | Informa la facturación por comprobantes vinculados.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Recupera revisión y partidas históricas, revisiones y auditoría del expediente paginada y filtrada por permisos.
-- =============================================
-- Firma: FRANCO LARA | Create date: 06/11/2026 | Numeración visible por año/mes de registro en Lima y correlativo mensual. Centro SAP FICO desde tienda cuando falta en partidas anteriores. Contactos activos de la tienda para impresión anterior.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Recupera la posicion del maestro para partidas antiguas que tenian el codigo interno en su lugar. Convierte la posicion entera al formato de la partida. Expone el estado comercial actual y la fecha de envío de la revisión consultada. Incluye la hora de envío en la consulta. Incluye la marca de ejecución terminada en la ficha.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_Presupuesto_Obtener
    @UsuarioId NVARCHAR(128),@Id BIGINT,@RevisionId BIGINT=NULL,@PaginaAuditoria INT=1
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario
            INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'PRESUPUESTOS.CONSULTAR')
            THROW 51300,N'[HYT_PERMISO] No tiene permiso para esta operación.',1;
        IF @PaginaAuditoria<1 OR @PaginaAuditoria>100000000 THROW 51301,N'[HYT_VALIDACION] Página no válida.',1;
        IF @RevisionId IS NULL SELECT TOP (1) @RevisionId=r.RevisionId FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=@Id ORDER BY r.NumeroRevision DESC;
        IF @RevisionId IS NULL BEGIN SELECT CONVERT(NVARCHAR(MAX),NULL) AS Datos;RETURN;END;
        DECLARE @Referencias TABLE(Entidad NVARCHAR(128) NOT NULL,RegistroId NVARCHAR(100) NOT NULL,PRIMARY KEY(Entidad,RegistroId));
        DECLARE @Permisos TABLE(Codigo NVARCHAR(100) NOT NULL PRIMARY KEY);
        INSERT INTO @Permisos(Codigo) SELECT DISTINCT permiso.CodigoPermiso FROM dbo.AspNetUserRoles AS rol INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId WHERE rol.UserId=@UsuarioId;
        INSERT INTO @Referencias(Entidad,RegistroId) VALUES(N'Presupuesto',CONVERT(NVARCHAR(100),@Id)),(N'PresupuestoRevision',CONVERT(NVARCHAR(100),@RevisionId));
        INSERT INTO @Referencias(Entidad,RegistroId) SELECT N'OrdenCompraCliente',CONVERT(NVARCHAR(100),oc.OrdenCompraId) FROM dbo.OrdenCompraCliente AS oc WHERE oc.PresupuestoId=@Id AND EXISTS(SELECT 1 FROM @Permisos AS permisoVista WHERE permisoVista.Codigo=N'OC_CLIENTE.CONSULTAR');
        INSERT INTO @Referencias(Entidad,RegistroId) SELECT N'GuiaConformidad',CONVERT(NVARCHAR(100),guia.GuiaId) FROM dbo.GuiaConformidad AS guia WHERE guia.PresupuestoId=@Id AND EXISTS(SELECT 1 FROM @Permisos AS permisoVista WHERE permisoVista.Codigo=N'GUIAS.CONSULTAR');
        INSERT INTO @Referencias(Entidad,RegistroId) SELECT N'Ejecucion',CONVERT(NVARCHAR(100),ejecucion.EjecucionId) FROM dbo.Ejecucion AS ejecucion WHERE ejecucion.PresupuestoId=@Id AND EXISTS(SELECT 1 FROM @Permisos AS permisoVista WHERE permisoVista.Codigo=N'EJECUCION.CONSULTAR');
        INSERT INTO @Referencias(Entidad,RegistroId) SELECT N'ConfirmacionFacturacion',CONVERT(NVARCHAR(100),confirmacion.ConfirmacionId) FROM dbo.ConfirmacionFacturacion AS confirmacion INNER JOIN dbo.OrdenCompraCliente AS oc ON oc.OrdenCompraId=confirmacion.OrdenCompraId WHERE oc.PresupuestoId=@Id AND EXISTS(SELECT 1 FROM @Permisos AS permisoVista WHERE permisoVista.Codigo=N'CONFIRMACIONES.CONSULTAR');
        INSERT INTO @Referencias(Entidad,RegistroId)
        SELECT N'ArchivoAdjunto',CONVERT(NVARCHAR(100),archivo.ArchivoId) FROM dbo.ArchivoAdjunto AS archivo
        WHERE EXISTS(SELECT 1 FROM dbo.OrdenCompraArchivo AS vinculo INNER JOIN @Referencias AS referencia ON referencia.Entidad=N'OrdenCompraCliente' AND referencia.RegistroId=CONVERT(NVARCHAR(100),vinculo.OrdenCompraId) WHERE vinculo.ArchivoId=archivo.ArchivoId)
           OR EXISTS(SELECT 1 FROM dbo.GuiaArchivo AS vinculo INNER JOIN @Referencias AS referencia ON referencia.Entidad=N'GuiaConformidad' AND referencia.RegistroId=CONVERT(NVARCHAR(100),vinculo.GuiaId) WHERE vinculo.ArchivoId=archivo.ArchivoId)
           OR EXISTS(SELECT 1 FROM dbo.ConfirmacionArchivo AS vinculo INNER JOIN @Referencias AS referencia ON referencia.Entidad=N'ConfirmacionFacturacion' AND referencia.RegistroId=CONVERT(NVARCHAR(100),vinculo.ConfirmacionId) WHERE vinculo.ArchivoId=archivo.ArchivoId);
        SELECT (SELECT p.PresupuestoId,p.NumeroPresupuesto AS NumeroInterno,
            correccion.NumeroDestino,correccion.LiberaNumero,correccion.PuedeEliminar,correccion.EjecucionAutomaticaId,
            CONVERT(BIT,CASE WHEN flujo.Estado=N'FACTURADA'
                AND EXISTS(SELECT 1 FROM @Permisos AS vista WHERE vista.Codigo=N'FACTURADO.CONSULTAR') THEN 1 ELSE 0 END) AS FacturadoComprobante,flujo.Estado AS EstadoComercial,p.ClienteId,p.TiendaId,p.TipoAtencion,p.Descripcion,p.FechaSolicitud,p.FechaRegistro,p.FechaActualizacion,p.VersionFila,
            CONVERT(BIT,CASE WHEN ejecucion.Estado<>N'CANCELADA' AND (ejecucion.FechaTerminoReal IS NOT NULL OR ejecucion.Estado=N'TERMINADA') THEN 1 ELSE 0 END) AS EjecucionTerminada,
            creador.Nombres AS UsuarioRegistro,editor.Nombres AS UsuarioActualizacion,contactosTienda.Nombres AS ContactosTienda,tienda.CentroSAPFICO AS TiendaCentroSAPFICO,
            JSON_QUERY((SELECT revision.RevisionId, revision.PresupuestoId, revision.NumeroRevision, revision.FechaEmision, revision.NumeroCotizacionCliente, revision.ClienteNombre, revision.ClienteDocumento, revision.ClienteDireccion, revision.TiendaNombre, revision.TiendaDireccion, revision.FechaEjecucion, revision.Trimestre, revision.VigenciaTexto, revision.CodigoSAPProveedor, revision.ContratoMarco, revision.Especialidad, revision.Coordinador, revision.Encargado, revision.Consideraciones, revision.Firmante, revision.CargoFirmante, revision.CodigoMoneda, revision.CodigoTipoIGV, revision.FechaDesdeTasaIGV, revision.TasaIGVAplicada, revision.Estado, revision.Subtotal, revision.Impuesto, revision.Total, revision.FechaRegistro, revision.UsuarioRegistro, revision.FechaActualizacion, revision.UsuarioActualizacion, revision.VersionFila, revision.ZonaTexto, revision.EmpresaSnapshotJson, revision.PoliticaCalculo, revision.FechaAprobacion, revision.FechaEnvio, revision.HoraEnvio, revision.TipoFormato, revision.DescripcionTrabajo, revision.SimboloMoneda, revision.TiendaCodigo FROM dbo.PresupuestoRevision AS revision WHERE revision.RevisionId=@RevisionId AND revision.PresupuestoId=p.PresupuestoId FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES)) AS Revision,
            JSON_QUERY((SELECT partida.PartidaId, partida.NumeroLinea, partida.Grupo, partida.MaterialId, partida.PartidaTarifarioId, CASE WHEN material.MaterialId IS NOT NULL AND (partida.Posicion IS NULL OR partida.Posicion = partida.CodigoInterno) THEN CONVERT(NVARCHAR(60), material.Posicion) ELSE partida.Posicion END AS Posicion, partida.CodigoInterno, partida.CodigoMaterialSAP, COALESCE(NULLIF(LTRIM(RTRIM(partida.CentroSAPFICO)),N''),tienda.CentroSAPFICO) AS CentroSAPFICO, partida.NumeroNecesidad, partida.TipoServicio, partida.Descripcion, partida.Unidad, partida.Cantidad, partida.PrecioOrigen, partida.CodigoMonedaOrigen, partida.CodigoTipoIGVOrigen, partida.PrecioUnitario, partida.BaseImponible, partida.Impuesto, partida.Total, partida.ZonasTexto, partida.OrigenPrecio, partida.MotivoPrecioManual FROM dbo.PresupuestoPartida AS partida LEFT JOIN dbo.ServicioMaterial AS material ON material.MaterialId=partida.MaterialId WHERE partida.RevisionId=@RevisionId ORDER BY partida.NumeroLinea FOR JSON PATH,INCLUDE_NULL_VALUES)) AS Partidas,
            JSON_QUERY((SELECT r.RevisionId,r.NumeroRevision,r.Estado,r.FechaEmision,r.CodigoMoneda,r.Total FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=p.PresupuestoId ORDER BY r.NumeroRevision DESC FOR JSON PATH,INCLUDE_NULL_VALUES)) AS Revisiones,
            oc.OrdenCompraId,oc.NumeroRegistroInterno AS NumeroInternoOC,oc.NumeroOCCliente,oc.Estado AS EstadoOC,oc.RevisionId AS RevisionOC,guia.GuiaId,guia.NumeroActa,guia.Estado AS EstadoGuia
        FROM dbo.Presupuesto AS p INNER JOIN dbo.Tienda AS tienda ON tienda.TiendaId=p.TiendaId
        INNER JOIN dbo.AspNetUsers AS creador ON creador.Id=p.UsuarioRegistro
        LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id=p.UsuarioActualizacion
        CROSS APPLY (SELECT TOP (1) actual.Estado,actual.FechaEnvio FROM dbo.PresupuestoRevision AS actual WHERE actual.PresupuestoId=p.PresupuestoId ORDER BY actual.NumeroRevision DESC) AS actual
        CROSS APPLY dbo.fn_Presupuesto_Estado(p.PresupuestoId,actual.Estado,actual.FechaEnvio) AS flujo
        LEFT JOIN dbo.OrdenCompraCliente AS oc ON oc.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.GuiaConformidad AS guia ON guia.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.Ejecucion AS ejecucion ON ejecucion.PresupuestoId=p.PresupuestoId
        OUTER APPLY (
            SELECT STRING_AGG(CONVERT(NVARCHAR(MAX),NULLIF(LTRIM(RTRIM(contacto.Nombre)),N'')),N' / ') WITHIN GROUP(ORDER BY contacto.ContactoId) AS Nombres
            FROM dbo.ContactoCliente AS contacto
            WHERE contacto.ClienteId=p.ClienteId AND contacto.TiendaId=p.TiendaId AND contacto.Activo=1
        ) AS contactosTienda
        OUTER APPLY dbo.fn_Presupuesto_Correccion(p.PresupuestoId,@RevisionId) AS correccion
        WHERE p.PresupuestoId=@Id AND p.FechaEliminacion IS NULL AND EXISTS (SELECT 1 FROM dbo.PresupuestoRevision AS r WHERE r.RevisionId=@RevisionId AND r.PresupuestoId=@Id)
        FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES) AS Datos;
        SELECT evento.EventoId,evento.Accion,evento.EstadoAnterior,evento.EstadoNuevo,evento.FechaRegistro,evento.FechaEvento,usuario.Nombres AS Usuario,evento.Motivo,evento.CambiosJson,evento.Entidad
        FROM dbo.EventoAuditoria AS evento INNER JOIN dbo.AspNetUsers AS usuario ON usuario.Id=evento.UsuarioId
        WHERE EXISTS(SELECT 1 FROM @Referencias AS referencia WHERE referencia.Entidad=evento.Entidad AND referencia.RegistroId=evento.RegistroId)
        ORDER BY evento.EventoId DESC OFFSET (CONVERT(BIGINT,@PaginaAuditoria)-1)*20 ROWS FETCH NEXT 20 ROWS ONLY;
        SELECT COUNT_BIG(1) AS Total FROM dbo.EventoAuditoria AS evento
        WHERE EXISTS(SELECT 1 FROM @Referencias AS referencia WHERE referencia.Entidad=evento.Entidad AND referencia.RegistroId=evento.RegistroId);
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_Presupuesto_RegistrarImpresion.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Audita únicamente el evento y el formato. No recibe ni almacena el documento.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Conserva HTML, formato y huella de una revisión con control de concurrencia y auditoría.
-- =============================================
-- Firma: FRANCO LARA | Create date: 07/11/2026 | Comprueba el permiso específico del perfil antes de realizar la acción.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_Presupuesto_RegistrarImpresion
    @UsuarioId NVARCHAR(128),@CorrelacionId UNIQUEIDENTIFIER,@RevisionId BIGINT,@VersionOriginal BINARY(8),
    @Formato NVARCHAR(10),@VersionFormato NVARCHAR(20)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT=0;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,N'PRESUPUESTOS.IMPRIMIR') = 0
            THROW 51700,N'[HYT_PERMISO] No tiene permiso para esta acción.',1;
        IF @@TRANCOUNT<>0 THROW 51302,N'[HYT_VALIDACION] La operación administra su transacción.',1;
        IF (SELECT COUNT(DISTINCT permiso.CodigoPermiso) FROM dbo.AspNetUsers AS usuario INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso IN (N'PRESUPUESTOS.CONSULTAR',N'REPORTES.CONSULTAR'))<>2
            THROW 51300,N'[HYT_PERMISO] No tiene permiso para generar impresiones.',1;
        IF @Formato IS NULL OR @Formato NOT IN (N'ANTERIOR',N'NUEVO') OR NULLIF(@VersionFormato,N'') IS NULL
            THROW 51322,N'[HYT_VALIDACION] Formato de impresión no válido.',1;
        BEGIN TRANSACTION;
        SET @Propia=1;
        DECLARE @Estado NVARCHAR(20);
        SELECT @Estado=revision.Estado FROM dbo.PresupuestoRevision AS revision WITH (UPDLOCK,HOLDLOCK)
        INNER JOIN dbo.Presupuesto AS p WITH (HOLDLOCK) ON p.PresupuestoId=revision.PresupuestoId AND p.FechaEliminacion IS NULL
        WHERE revision.RevisionId=@RevisionId AND revision.VersionFila=@VersionOriginal;
        IF @Estado IS NULL THROW 51309,N'[HYT_CONCURRENCIA] La revisión cambió mientras se generaba la impresión. Vuelve a consultarla.',1;
        DECLARE @Registro NVARCHAR(100)=CONVERT(NVARCHAR(100),@RevisionId),@Cambios NVARCHAR(MAX);
        SET @Cambios=(SELECT @Formato AS Formato,@VersionFormato AS VersionFormato FOR JSON PATH,WITHOUT_ARRAY_WRAPPER);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@CorrelacionId,N'PresupuestoRevision',@Registro,N'GENERAR_IMPRESION',@Estado,@Estado,NULL,NULL,@Cambios;
        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @Propia=1 AND XACT_STATE()<>0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_FiltroClienteTienda_Consultar.sql
-- Firma: FRANCO LARA | Create date: 12/12/2026 | Devuelve el FICO de la tienda en las opciones y la selección aplicada.
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Consulta opciones para los filtros de expedientes y resuelve los nombres para pantalla e impresión.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_FiltroClienteTienda_Consultar
    @UsuarioId NVARCHAR(128),
    @Pagina INT=1,
    @Busqueda NVARCHAR(200)=NULL,
    @ClienteId BIGINT=NULL,
    @TiendaId BIGINT=NULL,
    @Resolver BIT=0
AS
BEGIN
    SET NOCOUNT ON;

    BEGIN TRY
        IF NOT EXISTS
        (
            SELECT 1
            FROM dbo.AspNetUsers AS usuario
            INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1
              AND permiso.CodigoPermiso IN (N'PRESUPUESTOS.CONSULTAR',N'OC_CLIENTE.CONSULTAR',N'GUIAS.CONSULTAR')
        )
            THROW 51400,N'[HYT_PERMISO] No tiene permiso para consultar el selector de expedientes.',1;

        IF @Pagina NOT BETWEEN 1 AND 100000000 OR @ClienteId<=0 OR @TiendaId<=0
            OR (@TiendaId IS NOT NULL AND @ClienteId IS NULL)
            THROW 51407,N'[HYT_VALIDACION] Revisa el cliente, la tienda y la página.',1;

        IF @Resolver=1
        BEGIN
            SELECT cliente.Codigo,
                CASE WHEN cliente.TipoEntidad=N'NATURAL' THEN CONCAT(cliente.Nombres,N' ',cliente.Apellidos) ELSE cliente.RazonSocial END AS ClienteNombre,
                tienda.Codigo AS TiendaCodigo,tienda.Nombre AS TiendaNombre,tienda.CentroSAPFICO AS TiendaCentroSAPFICO
            FROM dbo.Cliente AS cliente
            LEFT JOIN dbo.Tienda AS tienda ON tienda.ClienteId=cliente.ClienteId AND tienda.TiendaId=@TiendaId
            WHERE cliente.ClienteId=@ClienteId AND (@TiendaId IS NULL OR tienda.TiendaId IS NOT NULL);
            RETURN;
        END;

        DECLARE @Patron NVARCHAR(410)=NULLIF(TRIM(@Busqueda),N'');
        IF @Patron IS NOT NULL
            SET @Patron=N'%'+REPLACE(REPLACE(REPLACE(REPLACE(@Patron,N'~',N'~~'),N'%',N'~%'),N'_',N'~_'),N'[',N'~[')+N'%';

        CREATE TABLE #Opciones (Id BIGINT NOT NULL,Codigo NVARCHAR(50) NOT NULL,Nombre NVARCHAR(301) NOT NULL,Fico NVARCHAR(50) NULL);
        IF @ClienteId IS NULL
        BEGIN
            INSERT INTO #Opciones (Id,Codigo,Nombre)
            SELECT cliente.ClienteId,cliente.Codigo,nombre.Valor
            FROM dbo.Cliente AS cliente
            CROSS APPLY (VALUES (CASE WHEN cliente.TipoEntidad=N'NATURAL' THEN CONCAT(cliente.Nombres,N' ',cliente.Apellidos) ELSE cliente.RazonSocial END)) AS nombre(Valor)
            WHERE @Patron IS NULL OR cliente.Codigo LIKE @Patron ESCAPE N'~'
                OR cliente.NumeroIdentificacion LIKE @Patron ESCAPE N'~' OR nombre.Valor LIKE @Patron ESCAPE N'~';
        END
        ELSE
        BEGIN
            INSERT INTO #Opciones (Id,Codigo,Nombre,Fico)
            SELECT tienda.TiendaId,tienda.Codigo,tienda.Nombre,tienda.CentroSAPFICO
            FROM dbo.Tienda AS tienda
            WHERE tienda.ClienteId=@ClienteId
              AND (@Patron IS NULL OR tienda.Codigo LIKE @Patron ESCAPE N'~'
                   OR tienda.Nombre LIKE @Patron ESCAPE N'~' OR tienda.CentroSAPFICO LIKE @Patron ESCAPE N'~');
        END;

        SELECT opcion.Id,opcion.Codigo,opcion.Nombre,opcion.Fico
        FROM #Opciones AS opcion
        ORDER BY opcion.Nombre,opcion.Codigo,opcion.Id
        OFFSET (CONVERT(BIGINT,@Pagina)-1)*20 ROWS FETCH NEXT 20 ROWS ONLY;
        SELECT COUNT_BIG(1) AS Total FROM #Opciones AS opcion;
        DROP TABLE #Opciones;
    END TRY
    BEGIN CATCH
        IF OBJECT_ID(N'tempdb..#Opciones') IS NOT NULL DROP TABLE #Opciones;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_SeguimientoOC_Guardar.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Excluye los presupuestos eliminados.
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Guarda la cantidad, valida la descripción y deriva la emisión de la fecha de llegada.
-- Firma: FRANCO LARA | Create date: 09/12/2026 | Exige envío previo para el alta de OC y registra la aceptación por OC aunque la revisión tenga una aprobación histórica por guía.
-- Firma: FRANCO LARA | Create date: 08/12/2026 | Guarda la posicion y evita repetirla para una misma OC del cliente. Conserva los importes historicos.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Exige envío previo en el alta documental y conserva expedientes aceptados antes del cambio.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Guarda Orden de Compra - Cliente con idempotencia, concurrencia, archivos y auditoría.
-- =============================================
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   06/11/2026
-- Description:   Aceptación automática auditada al crear OC, atómica con el documento; elimina aprobación previa; adjuntos por carpeta y número de documento.
-- =============================================
-- Firma: FRANCO LARA | Create date: 07/11/2026 | Distingue entre permisos de registro y edición del documento.
-- Firma: FRANCO LARA | Create date: 10/11/2026 | Permite cambios exclusivos de adjuntos en expedientes facturados.
USE [SistemaWebHYT];
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
CREATE OR ALTER PROCEDURE dbo.spu_SeguimientoOC_Guardar
    @UsuarioId NVARCHAR(128),@CorrelacionId UNIQUEIDENTIFIER,@PadreId BIGINT,@VersionPadre BINARY(8),@Datos NVARCHAR(MAX),
    @Id BIGINT=NULL,@VersionOriginal BINARY(8)=NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT=0;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,CASE WHEN @Id IS NULL THEN N'OC_CLIENTE.CREAR' ELSE N'OC_CLIENTE.MODIFICAR' END) = 0
            THROW 51700,N'[HYT_PERMISO] No tiene permiso para esta acción.',1;
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'OC_CLIENTE.EDITAR')
            THROW 51400,N'[HYT_PERMISO] No tiene permiso para esta operación documental.',1;
        IF @@TRANCOUNT<>0 THROW 51402,N'[HYT_VALIDACION] La operación administra su transacción.',1;
        IF @CorrelacionId IS NULL OR @CorrelacionId='00000000-0000-0000-0000-000000000000' OR @PadreId IS NULL OR @PadreId<=0 OR @Datos IS NULL OR ISJSON(@Datos)<>1 OR LEFT(LTRIM(@Datos),1)<>N'{'
            THROW 51403,N'[HYT_VALIDACION] Datos o identificador de operación no válidos.',1;
        DECLARE @Motivo NVARCHAR(1000)=NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos,N'$.MotivoCambio'))),N'');
        IF @Id IS NOT NULL AND @Motivo IS NULL THROW 51404,N'[HYT_VALIDACION] Indica el motivo de la modificación.',1;
        IF LEN(JSON_VALUE(@Datos,N'$.MotivoCambio'))>1000 THROW 51404,N'[HYT_VALIDACION] El motivo admite hasta 1000 caracteres.',1;
        IF NULLIF(JSON_VALUE(@Datos,N'$.RevisionId'),N'') IS NOT NULL AND TRY_CONVERT(BIGINT,NULLIF(JSON_VALUE(@Datos,N'$.RevisionId'),N'')) IS NULL THROW 51406,N'[HYT_VALIDACION] Formato no válido: RevisionId.',1;
        DECLARE @RevisionId BIGINT=TRY_CONVERT(BIGINT,NULLIF(JSON_VALUE(@Datos,N'$.RevisionId'),N''));
        IF @RevisionId IS NULL THROW 51407,N'[HYT_VALIDACION] Dato obligatorio: RevisionId.',1;
        IF EXISTS (SELECT 1 FROM OPENJSON(@Datos) AS campo WHERE campo.[key]=N'NumeroOCCliente' AND LEN(campo.value)>100) THROW 51405,N'[HYT_VALIDACION] Texto demasiado largo: NumeroOCCliente.',1;
        DECLARE @NumeroOCCliente NVARCHAR(100)=NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos,N'$.NumeroOCCliente'))),N'');
        IF @NumeroOCCliente IS NULL THROW 51407,N'[HYT_VALIDACION] Dato obligatorio: NumeroOCCliente.',1;
        DECLARE @FechaRecepcionOC DATE=TRY_CONVERT(DATE,NULLIF(JSON_VALUE(@Datos,N'$.FechaRecepcionOC'),N''),23);
        IF @FechaRecepcionOC IS NULL OR LEN(JSON_VALUE(@Datos,N'$.FechaRecepcionOC'))<>10
            THROW 51407,N'[HYT_VALIDACION] Indica una fecha de llegada OC válida.',1;
        DECLARE @FechaEmisionOC DATE=@FechaRecepcionOC;
        DECLARE @CantidadTexto NVARCHAR(4000)=JSON_VALUE(@Datos,N'$.Cantidad');
        DECLARE @Cantidad DECIMAL(19,2)=TRY_CONVERT(DECIMAL(19,2),@CantidadTexto);
        IF EXISTS (SELECT 1 FROM OPENJSON(@Datos) AS campo WHERE campo.[key]=N'Cantidad' AND campo.[type] NOT IN (0,2))
            OR (@CantidadTexto IS NOT NULL AND
                (@Cantidad IS NULL OR @CantidadTexto COLLATE Latin1_General_100_BIN2 LIKE N'%[^0-9.]%'
                    OR (CHARINDEX(N'.',@CantidadTexto)>0 AND LEN(@CantidadTexto)-CHARINDEX(N'.',@CantidadTexto)>2)))
            THROW 51406,N'[HYT_VALIDACION] Indica una cantidad mayor o igual a cero con hasta dos decimales.',1;
        IF EXISTS (SELECT 1 FROM OPENJSON(@Datos) AS campo WHERE campo.[key]=N'Posicion' AND (campo.[type] NOT IN (0,1) OR LEN(TRIM(campo.value))>30))
            THROW 51405,N'[HYT_VALIDACION] La posición de la OC debe ser texto de hasta 30 caracteres.',1;
        DECLARE @Posicion NVARCHAR(30)=NULLIF(TRIM(JSON_VALUE(@Datos,N'$.Posicion')),N'');
        IF EXISTS (SELECT 1 FROM OPENJSON(@Datos) AS campo WHERE campo.[key]=N'Observacion' AND (campo.[type] NOT IN (0,1) OR LEN(campo.value)>2000)) THROW 51405,N'[HYT_VALIDACION] La descripción debe ser texto de hasta 2000 caracteres.',1;
        DECLARE @Observacion NVARCHAR(2000)=NULLIF(TRIM(N' '+NCHAR(9)+NCHAR(10)+NCHAR(13)+NCHAR(160) FROM JSON_VALUE(@Datos,N'$.Observacion')),N'');
        DECLARE @TipoOperacion NVARCHAR(40)=N'OC_GUARDAR',@Huella CHAR(64)=CONVERT(CHAR(64),HASHBYTES('SHA2_256',CONVERT(VARBINARY(MAX),CONCAT(CONVERT(NVARCHAR(MAX),N'OC_GUARDAR|'),@PadreId,N'|',COALESCE(@Id,0),N'|',CONVERT(NVARCHAR(16),@VersionOriginal,2),N'|',CONVERT(NVARCHAR(16),@VersionPadre,2),N'|',@Datos))),2);
        BEGIN TRANSACTION;
        SET @Propia=1;
        DECLARE @Resultado BIGINT,@ArchivoId BIGINT,@ActorAnterior NVARCHAR(128),@HuellaAnterior CHAR(64),@TipoAnterior NVARCHAR(40),@PadreAnterior BIGINT;
        SELECT @Resultado=operacion.RegistroId,@ArchivoId=operacion.ArchivoId,@ActorAnterior=operacion.UsuarioId,@HuellaAnterior=operacion.Huella,@TipoAnterior=operacion.TipoOperacion,@PadreAnterior=operacion.PadreId
        FROM dbo.DocumentoOperacion AS operacion WITH (UPDLOCK,HOLDLOCK) WHERE operacion.OperacionId=@CorrelacionId;
        IF @Resultado IS NOT NULL
        BEGIN
            IF @ActorAnterior<>@UsuarioId OR @HuellaAnterior<>@Huella OR @TipoAnterior<>@TipoOperacion OR @PadreAnterior<>@PadreId
                THROW 51409,N'[HYT_VALIDACION] Este identificador de operación ya se usó con otros datos. Vuelve a abrir el formulario.',1;
            COMMIT TRANSACTION;
            SELECT @Resultado AS Id,@ArchivoId AS ArchivoId;
            RETURN;
        END;
        DECLARE @PresupuestoId BIGINT,@ClienteId BIGINT,@TipoAtencion NVARCHAR(20),@EstadoPresupuesto NVARCHAR(20),@FechaEnvio DATE,@Moneda NVARCHAR(3),@Estado NVARCHAR(40)=N'REGISTRADA',@Anterior NVARCHAR(MAX),@Nuevo NVARCHAR(MAX);
        SET @PresupuestoId=@PadreId;
        SELECT @TipoAtencion=p.TipoAtencion,@ClienteId=p.ClienteId FROM dbo.Presupuesto AS p WITH (UPDLOCK,HOLDLOCK) WHERE p.FechaEliminacion IS NULL AND p.PresupuestoId=@PresupuestoId;
        IF @TipoAtencion IS NULL THROW 51410,N'[HYT_VALIDACION] El presupuesto no existe.',1;
        IF NOT EXISTS (SELECT 1 FROM dbo.Presupuesto AS p WHERE p.PresupuestoId=@PadreId AND p.VersionFila=@VersionPadre)
            THROW 51411,N'[HYT_CONCURRENCIA] El presupuesto cambió. Vuelve a consultarlo.',1;
        SELECT TOP (1) @EstadoPresupuesto=r.Estado,@FechaEnvio=r.FechaEnvio FROM dbo.PresupuestoRevision AS r WITH (HOLDLOCK) WHERE r.PresupuestoId=@PresupuestoId ORDER BY r.NumeroRevision DESC;
        IF @EstadoPresupuesto IS NULL OR @EstadoPresupuesto=N'CANCELADO' THROW 51412,N'[HYT_VALIDACION] El presupuesto no admite este registro.',1;
        IF @Id IS NOT NULL
        BEGIN
            SELECT @Anterior=(SELECT documento.RevisionId, documento.NumeroOCCliente, documento.Posicion, documento.Cantidad, documento.FechaEmisionOC, documento.FechaRecepcionOC, documento.Importe, documento.Observacion, documento.NumeroRegistroInterno, documento.CodigoMoneda, documento.Estado FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES),@Estado=documento.Estado
            FROM dbo.OrdenCompraCliente AS documento WITH (UPDLOCK,HOLDLOCK) WHERE documento.OrdenCompraId=@Id AND documento.PresupuestoId=@PadreId AND documento.VersionFila=@VersionOriginal;
            IF @Anterior IS NULL THROW 51411,N'[HYT_CONCURRENCIA] El registro cambió o no pertenece al expediente. Vuelve a consultarlo.',1;
        END;
        IF @FechaRecepcionOC=TRY_CONVERT(DATE,JSON_VALUE(@Anterior,N'$.FechaRecepcionOC'),23)
            SET @FechaEmisionOC=TRY_CONVERT(DATE,JSON_VALUE(@Anterior,N'$.FechaEmisionOC'),23);

        SET @Posicion=COALESCE(@Posicion,JSON_VALUE(@Anterior,N'$.Posicion'));
        IF @Id IS NULL AND @Posicion IS NULL
            THROW 51407,N'[HYT_VALIDACION] Completa la posición de la orden de compra.',1;

        IF @Posicion IS NOT NULL
        BEGIN
            -- Serializa las altas y cambios del cliente aunque los presupuestos sean distintos.
            DECLARE @Bloqueo INT,@Recurso NVARCHAR(255)=CONCAT(N'HYT:OCCliente:',@ClienteId);
            EXEC @Bloqueo=sys.sp_getapplock @Resource=@Recurso,@LockMode=N'Exclusive',@LockOwner=N'Transaction',@LockTimeout=10000;
            IF @Bloqueo<0
                THROW 51411,N'[HYT_CONCURRENCIA] No se pudo verificar la posición. Vuelve a intentarlo.',1;
            IF EXISTS (
                SELECT 1
                FROM dbo.OrdenCompraCliente AS orden
                INNER JOIN dbo.Presupuesto AS presupuesto ON presupuesto.PresupuestoId=orden.PresupuestoId
                WHERE presupuesto.ClienteId=@ClienteId AND orden.NumeroOCCliente=@NumeroOCCliente
                    AND orden.Posicion=@Posicion AND orden.PresupuestoId<>@PresupuestoId)
                THROW 51413,N'[HYT_VALIDACION] Esa posición ya está registrada para esta OC del cliente.',1;
        END;

        DECLARE @Facturada BIT=0;
        IF EXISTS (SELECT 1 FROM dbo.OrdenCompraCliente AS oc INNER JOIN dbo.ReferenciaComprobanteExterno AS referencia ON referencia.OrdenCompraId=oc.OrdenCompraId AND referencia.Vigente=1 WHERE oc.PresupuestoId=@PresupuestoId)
            SET @Facturada=1;
        IF @Facturada=1
            AND (@Id IS NULL
                OR (JSON_QUERY(@Datos,N'$.Adjunto') IS NULL
                    AND NOT EXISTS (SELECT 1 FROM OPENJSON(JSON_QUERY(@Datos,N'$.RetirarAdjuntos'))))
                OR @RevisionId IS DISTINCT FROM TRY_CONVERT(BIGINT,JSON_VALUE(@Anterior,N'$.RevisionId'))
                OR @NumeroOCCliente IS DISTINCT FROM JSON_VALUE(@Anterior,N'$.NumeroOCCliente')
                OR @FechaEmisionOC IS DISTINCT FROM TRY_CONVERT(DATE,JSON_VALUE(@Anterior,N'$.FechaEmisionOC'))
                OR @FechaRecepcionOC IS DISTINCT FROM TRY_CONVERT(DATE,JSON_VALUE(@Anterior,N'$.FechaRecepcionOC'))
                OR @Posicion IS DISTINCT FROM JSON_VALUE(@Anterior,N'$.Posicion')
                OR @Cantidad IS DISTINCT FROM TRY_CONVERT(DECIMAL(19,2),JSON_VALUE(@Anterior,N'$.Cantidad'))
                OR @Observacion IS DISTINCT FROM JSON_VALUE(@Anterior,N'$.Observacion'))
            THROW 51412,N'[HYT_VALIDACION] En un expediente facturado solo puedes agregar o retirar adjuntos. Retira el marcado facturado para cambiar otros datos.',1;
        IF @Observacion IS NULL AND @Facturada=0
            THROW 51407,N'[HYT_VALIDACION] Completa la descripción de la orden de compra.',1;
        IF @Id IS NULL AND EXISTS (SELECT 1 FROM dbo.OrdenCompraCliente AS documento WITH (UPDLOCK,HOLDLOCK) WHERE documento.PresupuestoId=@PadreId) THROW 51413,N'[HYT_VALIDACION] Ya existe este registro. Ábrelo para consultar o modificar.',1;
        DECLARE @FechaEnvioRevision DATE,@EstadoRevision NVARCHAR(20),@TotalRevision DECIMAL(19,2);
        SELECT @FechaEnvioRevision=r.FechaEnvio,@EstadoRevision=r.Estado,@TotalRevision=r.Total,@Moneda=r.CodigoMoneda FROM dbo.PresupuestoRevision AS r WITH (HOLDLOCK) WHERE r.PresupuestoId=@PresupuestoId AND r.RevisionId=@RevisionId;
        IF @EstadoRevision IS NULL OR @TotalRevision IS NULL OR @EstadoRevision NOT IN (N'BORRADOR',N'ENVIADO',N'OBSERVADO',N'APROBADO')
            THROW 51414,N'[HYT_VALIDACION] El presupuesto debe estar vigente y tener sus importes completos para registrar la OC.',1;
        IF (@Id IS NULL OR @RevisionId<>TRY_CONVERT(BIGINT,JSON_VALUE(@Anterior,N'$.RevisionId')))
            AND (@FechaEnvio IS NULL OR @FechaEnvioRevision IS NULL)
            THROW 51416,N'[HYT_VALIDACION] Marca el presupuesto como Enviada e indica la fecha de envío antes de registrar la OC.',1;
        IF @Estado=N'CANCELADA' THROW 51415,N'[HYT_VALIDACION] Reactiva la OC antes de editarla.',1;
        IF @Id IS NOT NULL AND (@Estado=N'CERRADA_OPERATIVAMENTE' OR EXISTS (SELECT 1 FROM dbo.ConfirmacionFacturacion AS confirmacion WHERE confirmacion.OrdenCompraId=@Id AND confirmacion.Vigente=1))
            AND (@RevisionId<>TRY_CONVERT(BIGINT,JSON_VALUE(@Anterior,N'$.RevisionId')) OR @NumeroOCCliente<>JSON_VALUE(@Anterior,N'$.NumeroOCCliente')
                OR @FechaEmisionOC<>TRY_CONVERT(DATE,JSON_VALUE(@Anterior,N'$.FechaEmisionOC'),23) OR @FechaRecepcionOC<>TRY_CONVERT(DATE,JSON_VALUE(@Anterior,N'$.FechaRecepcionOC'),23)
                OR @Posicion IS DISTINCT FROM JSON_VALUE(@Anterior,N'$.Posicion'))
            THROW 51415,N'[HYT_VALIDACION] Reabre la OC o retira su confirmación antes de corregir sus datos principales.',1;
        DECLARE @NumeroInterno NVARCHAR(40);
        IF @Id IS NULL EXEC dbo.spu_ObtenerNumeroInterno @TipoRegistro=N'OC_CLIENTE',@NumeroInterno=@NumeroInterno OUTPUT;
        IF @Id IS NULL
        BEGIN
            INSERT INTO dbo.OrdenCompraCliente (RevisionId,NumeroOCCliente,Posicion,Cantidad,FechaEmisionOC,FechaRecepcionOC,Observacion,PresupuestoId,UsuarioRegistro,NumeroRegistroInterno,CodigoMoneda) VALUES (@RevisionId,@NumeroOCCliente,@Posicion,@Cantidad,@FechaEmisionOC,@FechaRecepcionOC,@Observacion,@PadreId,@UsuarioId,@NumeroInterno,@Moneda);
            SET @Id=CONVERT(BIGINT,SCOPE_IDENTITY());
        END
        ELSE UPDATE dbo.OrdenCompraCliente SET RevisionId=@RevisionId,NumeroOCCliente=@NumeroOCCliente,Posicion=@Posicion,Cantidad=@Cantidad,FechaEmisionOC=@FechaEmisionOC,FechaRecepcionOC=@FechaRecepcionOC,Observacion=@Observacion,CodigoMoneda=@Moneda,FechaActualizacion=SYSUTCDATETIME(),UsuarioActualizacion=@UsuarioId WHERE OrdenCompraId=@Id;
        DECLARE @ArchivoJson NVARCHAR(MAX)=JSON_QUERY(@Datos,N'$.Adjunto'),@Retirados NVARCHAR(MAX)=COALESCE(JSON_QUERY(@Datos,N'$.RetirarAdjuntos'),N'[]');
        IF LEFT(LTRIM(@Retirados),1)<>N'[' THROW 51418,N'[HYT_VALIDACION] Selección de adjuntos no válida.',1;
        IF EXISTS (SELECT 1 FROM OPENJSON(@Retirados) AS entrada WHERE entrada.type<>2 OR TRY_CONVERT(BIGINT,entrada.value) IS NULL OR NOT EXISTS (SELECT 1 FROM dbo.OrdenCompraArchivo AS vinculo WHERE vinculo.OrdenCompraId=@Id AND vinculo.ArchivoId=TRY_CONVERT(BIGINT,entrada.value)))
            THROW 51418,N'[HYT_VALIDACION] Un adjunto no pertenece a este documento.',1;
        IF @Motivo IS NULL AND EXISTS (SELECT 1 FROM OPENJSON(@Retirados)) THROW 51418,N'[HYT_VALIDACION] Indica el motivo del retiro de adjuntos.',1;
        DECLARE @ArchivosRetirados TABLE (ArchivoId BIGINT NOT NULL,NombreOriginal NVARCHAR(255) NOT NULL);
        UPDATE archivo SET Retirado=1,FechaActualizacion=SYSUTCDATETIME(),UsuarioActualizacion=@UsuarioId
        OUTPUT inserted.ArchivoId,inserted.NombreOriginal INTO @ArchivosRetirados (ArchivoId,NombreOriginal)
        FROM dbo.ArchivoAdjunto AS archivo INNER JOIN dbo.OrdenCompraArchivo AS vinculo ON vinculo.ArchivoId=archivo.ArchivoId AND vinculo.OrdenCompraId=@Id
        WHERE archivo.Retirado=0 AND EXISTS (SELECT 1 FROM OPENJSON(@Retirados) AS entrada WHERE TRY_CONVERT(BIGINT,entrada.value)=archivo.ArchivoId);
        INSERT INTO dbo.EventoAuditoria (CorrelacionId,Entidad,RegistroId,Accion,EstadoAnterior,EstadoNuevo,UsuarioId,Motivo,CambiosJson)
        SELECT @CorrelacionId,N'ArchivoAdjunto',CONVERT(NVARCHAR(100),retirado.ArchivoId),N'RETIRAR',N'VIGENTE',N'RETIRADO',@UsuarioId,@Motivo,
            (SELECT retirado.NombreOriginal AS NombreOriginal FOR JSON PATH,WITHOUT_ARRAY_WRAPPER)
        FROM @ArchivosRetirados AS retirado;
        IF @ArchivoJson IS NOT NULL
        BEGIN
            DECLARE @Nombre NVARCHAR(255)=JSON_VALUE(@ArchivoJson,N'$.NombreOriginal'),@Clave NVARCHAR(500)=JSON_VALUE(@ArchivoJson,N'$.ClaveAlmacenamiento'),@TipoContenido NVARCHAR(150)=JSON_VALUE(@ArchivoJson,N'$.TipoContenido'),
                @Tamano BIGINT=TRY_CONVERT(BIGINT,JSON_VALUE(@ArchivoJson,N'$.TamanoBytes')),@SHA CHAR(64)=JSON_VALUE(@ArchivoJson,N'$.SHA256'),@Extension NVARCHAR(5);
            SET @Extension=CASE @TipoContenido WHEN N'application/pdf' THEN N'.pdf' WHEN N'image/png' THEN N'.png' WHEN N'image/jpeg' THEN N'.jpg' END;
            IF NULLIF(@Nombre,N'') IS NULL OR @Tamano IS NULL OR @Tamano<=0 OR @Tamano>15728640 OR @Extension IS NULL OR LEN(JSON_VALUE(@ArchivoJson,N'$.NombreOriginal'))>255
                OR LEN(JSON_VALUE(@ArchivoJson,N'$.SHA256'))<>64 OR @SHA LIKE '%[^0-9a-fA-F]%' OR @SHA IS NULL OR @Clave IS NULL OR (@Clave COLLATE Latin1_General_100_BIN2<>LOWER(REPLACE(CONVERT(NVARCHAR(36),@CorrelacionId),N'-',N''))+@Extension AND @Clave COLLATE Latin1_General_100_BIN2<>N'OCCliente/'+dbo.fn_ArchivoSegmento(@NumeroOCCliente)+N'/'+LOWER(REPLACE(CONVERT(NVARCHAR(36),@CorrelacionId),N'-',N''))+@Extension)
                THROW 51419,N'[HYT_VALIDACION] Metadatos del adjunto no válidos.',1;
            INSERT INTO dbo.ArchivoAdjunto (NombreOriginal,ClaveAlmacenamiento,TipoContenido,TamanoBytes,SHA256,UsuarioRegistro)
            VALUES (@Nombre,@Clave,@TipoContenido,@Tamano,@SHA,@UsuarioId);
            SET @ArchivoId=CONVERT(BIGINT,SCOPE_IDENTITY());
            INSERT INTO dbo.OrdenCompraArchivo (OrdenCompraId,ArchivoId) VALUES (@Id,@ArchivoId);
            DECLARE @RegistroArchivo NVARCHAR(100)=CONVERT(NVARCHAR(100),@ArchivoId),@DetalleArchivo NVARCHAR(MAX)=(SELECT @Nombre AS NombreOriginal,@TipoContenido AS TipoContenido,@Tamano AS TamanoBytes,@SHA AS SHA256 FOR JSON PATH,WITHOUT_ARRAY_WRAPPER);
            EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@CorrelacionId,N'ArchivoAdjunto',@RegistroArchivo,N'CREAR',NULL,N'VIGENTE',NULL,NULL,@DetalleArchivo;
        END;
        SELECT @Nuevo=(SELECT actual.RevisionId, actual.NumeroOCCliente, actual.Posicion, actual.Cantidad, actual.FechaEmisionOC, actual.FechaRecepcionOC, actual.Importe, actual.Observacion, actual.NumeroRegistroInterno, actual.CodigoMoneda, actual.Estado FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES) FROM dbo.OrdenCompraCliente AS actual WHERE actual.OrdenCompraId=@Id;
        DECLARE @Cambios NVARCHAR(MAX)=(SELECT JSON_QUERY(@Anterior) AS Anterior,JSON_QUERY(@Nuevo) AS Nuevo,@ArchivoId AS ArchivoAgregado,JSON_QUERY(JSON_QUERY(@Datos,N'$.RetirarAdjuntos')) AS ArchivosRetirados FOR JSON PATH,WITHOUT_ARRAY_WRAPPER),
            @Registro NVARCHAR(100)=CONVERT(NVARCHAR(100),@Id),@Accion NVARCHAR(60)=CASE WHEN @Anterior IS NULL THEN N'CREAR' ELSE N'ACTUALIZAR' END;
        DECLARE @EstadoAnterior NVARCHAR(40)=CASE WHEN @Anterior IS NULL THEN NULL ELSE @Estado END;
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@CorrelacionId,N'OrdenCompraCliente',@Registro,@Accion,@EstadoAnterior,@Estado,NULL,@Motivo,@Cambios;
        IF @Anterior IS NULL
        BEGIN
            DECLARE @EstadoAnteriorAceptacion NVARCHAR(20)=N'ENVIADO',
                @FechaAceptacionAutomatica DATE=CONVERT(DATE,DATEADD(HOUR,-5,SYSUTCDATETIME()));
            UPDATE dbo.PresupuestoRevision SET Estado=N'APROBADO',FechaAprobacion=@FechaAceptacionAutomatica,
                FechaActualizacion=SYSUTCDATETIME(),UsuarioActualizacion=@UsuarioId WHERE RevisionId=@RevisionId;
            DECLARE @RegistroRevision NVARCHAR(100)=CONVERT(NVARCHAR(100),@RevisionId),
                @MotivoAceptacion NVARCHAR(1000)=N'Aceptación automática por registro de OC.',
                @DetalleAceptacion NVARCHAR(MAX)=(SELECT @EstadoAnteriorAceptacion AS EstadoAnterior,N'APROBADO' AS EstadoNuevo,
                    @FechaAceptacionAutomatica AS FechaEvento,N'OC' AS TipoDocumento,@Id AS DocumentoId FOR JSON PATH,WITHOUT_ARRAY_WRAPPER);
            EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@CorrelacionId,N'PresupuestoRevision',@RegistroRevision,N'CAMBIAR_ESTADO',
                @EstadoAnteriorAceptacion,N'APROBADO',NULL,@MotivoAceptacion,@DetalleAceptacion;
        END;
        UPDATE dbo.Presupuesto SET FechaActualizacion=SYSUTCDATETIME(),UsuarioActualizacion=@UsuarioId WHERE PresupuestoId=@PresupuestoId;
        INSERT INTO dbo.DocumentoOperacion (OperacionId,TipoOperacion,PadreId,RegistroId,ArchivoId,Huella,UsuarioId)
        VALUES (@CorrelacionId,@TipoOperacion,@PadreId,@Id,@ArchivoId,@Huella,@UsuarioId);
        COMMIT TRANSACTION;
        SELECT @Id AS Id,@ArchivoId AS ArchivoId;
    END TRY
    BEGIN CATCH
        IF @Propia=1 AND XACT_STATE()<>0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_SeguimientoOC_Obtener.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Excluye los presupuestos eliminados.
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Devuelve la cantidad de la OC y el centro SAP FICO para preparar el envío de confirmación.
-- Firma: FRANCO LARA | Create date: 08/12/2026 | Devuelve la posicion de la OC en la ficha.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Presenta el estado comercial del presupuesto en la ficha documental. Devuelve el avance comercial de la OC para la ficha.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Consulta Orden de Compra - Cliente, contexto, adjuntos e historial paginado.
-- =============================================
-- Firma: FRANCO LARA | Create date: 06/11/2026 | Numeración visible del presupuesto por año/mes de registro en Lima y correlativo mensual.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_SeguimientoOC_Obtener
    @UsuarioId NVARCHAR(128),@Id BIGINT=NULL,@PadreId BIGINT=NULL,@PaginaAuditoria INT=1
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'OC_CLIENTE.CONSULTAR')
            THROW 51400,N'[HYT_PERMISO] No tiene permiso para esta operación documental.',1;
        IF @PaginaAuditoria<1 OR @PaginaAuditoria>100000000 THROW 51420,N'[HYT_VALIDACION] Página no válida.',1;
        IF @Id IS NULL AND @PadreId IS NULL THROW 51420,N'[HYT_VALIDACION] Selecciona el expediente.',1;
        DECLARE @PadreReal BIGINT;
        IF @Id IS NOT NULL SELECT @PadreReal=documento.PresupuestoId FROM dbo.OrdenCompraCliente AS documento WHERE documento.OrdenCompraId=@Id;
        IF @Id IS NOT NULL AND (@PadreReal IS NULL OR (@PadreId IS NOT NULL AND @PadreId<>@PadreReal)) THROW 51420,N'[HYT_VALIDACION] El registro no pertenece al expediente.',1;
        IF @Id IS NOT NULL SET @PadreId=@PadreReal;
        ELSE SELECT @Id=documento.OrdenCompraId FROM dbo.OrdenCompraCliente AS documento WHERE documento.PresupuestoId=@PadreId;
        DECLARE @PresupuestoId BIGINT;
        SET @PresupuestoId=@PadreId;
        SELECT (SELECT N'OC' AS Tipo,@PadreId AS PadreId,p.PresupuestoId,p.NumeroPresupuesto AS PresupuestoNumero,p.TipoAtencion,p.ClienteId,p.TiendaId,
            fuente.RevisionId AS RevisionPresupuestoId,fuente.NumeroRevision,fuente.ClienteNombre,fuente.TiendaNombre,tienda.CentroSAPFICO AS TiendaCentroSAPFICO,flujo.Estado AS EstadoPresupuesto,fuente.CodigoMoneda,fuente.Total AS TotalPresupuesto,
            p.VersionFila AS VersionPadre,oc.OrdenCompraId,oc.NumeroRegistroInterno AS NumeroInternoOC,oc.NumeroOCCliente,oc.Estado AS EstadoOC,flujoOC.Estado AS EstadoComercialOC,
            guia.GuiaId,guia.NumeroActa,guia.Estado AS EstadoGuia,ejecucion.EjecucionId,ejecucion.Estado AS EstadoEjecucion,
            confirmacion.ConfirmacionId,confirmacion.NumeroConfirmacion,confirmacion.FechaConfirmacion,
            JSON_QUERY((SELECT documento.OrdenCompraId, documento.PresupuestoId, documento.RevisionId, documento.NumeroOCCliente, documento.Posicion, documento.Cantidad, documento.FechaEmisionOC, documento.FechaRecepcionOC, documento.Importe, documento.Observacion, documento.NumeroRegistroInterno, documento.CodigoMoneda, documento.Estado, documento.FechaRegistro, documento.FechaActualizacion, documento.VersionFila,creador.Nombres AS UsuarioRegistro,editor.Nombres AS UsuarioActualizacion,documento.Estado AS EstadoDocumento
                FROM dbo.OrdenCompraCliente AS documento INNER JOIN dbo.AspNetUsers AS creador ON creador.Id=documento.UsuarioRegistro
                LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id=documento.UsuarioActualizacion WHERE documento.OrdenCompraId=@Id FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES)) AS Documento,
            JSON_QUERY((SELECT r.RevisionId,r.NumeroRevision,r.FechaEmision,r.CodigoMoneda,r.Total,r.Estado FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=p.PresupuestoId ORDER BY r.NumeroRevision DESC FOR JSON PATH,INCLUDE_NULL_VALUES)) AS Revisiones,
            JSON_QUERY((SELECT anterior.ConfirmacionId,anterior.NumeroConfirmacion,anterior.FechaConfirmacion,anterior.Vigente FROM dbo.ConfirmacionFacturacion AS anterior WHERE anterior.OrdenCompraId=oc.OrdenCompraId ORDER BY anterior.ConfirmacionId DESC FOR JSON PATH,INCLUDE_NULL_VALUES)) AS Confirmaciones,
            JSON_QUERY((SELECT archivo.ArchivoId,archivo.NombreOriginal,archivo.TipoContenido,archivo.TamanoBytes,archivo.SHA256,archivo.Retirado,archivo.FechaRegistro,usuario.Nombres AS UsuarioRegistro,archivo.VersionFila
                FROM dbo.OrdenCompraArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId
                INNER JOIN dbo.AspNetUsers AS usuario ON usuario.Id=archivo.UsuarioRegistro WHERE vinculo.OrdenCompraId=@Id ORDER BY archivo.ArchivoId FOR JSON PATH,INCLUDE_NULL_VALUES)) AS Adjuntos
        FROM dbo.Presupuesto AS p
        LEFT JOIN dbo.Tienda AS tienda ON tienda.TiendaId=p.TiendaId
        OUTER APPLY (SELECT TOP (1) r.RevisionId,r.NumeroRevision,r.ClienteNombre,r.TiendaNombre,r.Estado,r.FechaEnvio,r.CodigoMoneda,r.Total FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=p.PresupuestoId ORDER BY r.NumeroRevision DESC) AS fuente
        CROSS APPLY dbo.fn_Presupuesto_Estado(p.PresupuestoId,fuente.Estado,fuente.FechaEnvio) AS flujo
        LEFT JOIN dbo.OrdenCompraCliente AS oc ON oc.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.GuiaConformidad AS guia ON guia.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.Ejecucion AS ejecucion ON ejecucion.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.ConfirmacionFacturacion AS confirmacion ON confirmacion.OrdenCompraId=oc.OrdenCompraId AND confirmacion.Vigente=1
        LEFT JOIN dbo.ReferenciaComprobanteExterno AS referencia ON referencia.OrdenCompraId=oc.OrdenCompraId AND referencia.Vigente=1
        CROSS APPLY dbo.fn_OrdenCompraCliente_Estado(oc.Estado,ejecucion.Estado,ejecucion.FechaTerminoReal,confirmacion.ConfirmacionId,referencia.ReferenciaId) AS flujoOC
        WHERE p.FechaEliminacion IS NULL AND p.PresupuestoId=@PresupuestoId FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES) AS Datos;
        SELECT evento.EventoId,evento.Accion,evento.EstadoAnterior,evento.EstadoNuevo,evento.FechaRegistro,evento.FechaEvento,usuario.Nombres AS Usuario,evento.Motivo,evento.CambiosJson
        FROM dbo.EventoAuditoria AS evento INNER JOIN dbo.AspNetUsers AS usuario ON usuario.Id=evento.UsuarioId
        WHERE evento.Entidad=N'OrdenCompraCliente' AND evento.RegistroId=CONVERT(NVARCHAR(100),@Id)
        ORDER BY evento.EventoId DESC OFFSET (CONVERT(BIGINT,@PaginaAuditoria)-1)*20 ROWS FETCH NEXT 20 ROWS ONLY;
        SELECT COUNT_BIG(1) AS Total FROM dbo.EventoAuditoria AS evento WHERE evento.Entidad=N'OrdenCompraCliente' AND evento.RegistroId=CONVERT(NVARCHAR(100),@Id);
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_SeguimientoOC_Listar.sql
-- Firma: FRANCO LARA | Create date: 12/12/2026 | Devuelve el FICO junto al nombre de tienda del presupuesto.
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Filtra por cliente y tienda y expone la fecha y el indicador filtrable de subida a plataforma. Devuelve el subtotal sin IGV de la revisión de presupuesto vinculada como Importe.
-- Firma: FRANCO LARA | Create date: 08/12/2026 | Lista la posicion y usa el total de la revision vinculada.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Filtra y cuenta los cuatro estados según documentos vigentes. Expone la ejecución compartida y la disponibilidad de guía para las acciones.
-- Firma: FRANCO LARA | Create date: 17/11/2026 | Usa la referencia vigente para el listado de OC, su comprobante y sus pendientes.
-- Firma: FRANCO LARA | Create date: 10/11/2026 | Integra comprobantes emitidos y sus OC facturadas.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Lista Orden de Compra - Cliente por fecha/búsqueda, adjuntos y confirmación; veinte por página.
-- =============================================
-- Firma: FRANCO LARA | Create date: 05/11/2026 | Filtros cliente y tienda conservados desde dashboard.
-- Firma: FRANCO LARA | Create date: 06/11/2026 | Numeración visible del presupuesto por año/mes de registro en Lima y correlativo mensual; incluye número de Guía y cantidad de adjuntos según permiso GUIAS.CONSULTAR. KPI globales por estado y filtros de confirmación/facturación pendientes.
-- Firma: FRANCO LARA | Create date: 11/11/2026 | Agrega fecha de recepción y comprobante emitido para el reporte del listado.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_SeguimientoOC_Listar
    @UsuarioId NVARCHAR(128),@Desde DATETIME2(3),@HastaExclusiva DATETIME2(3),@Pagina INT=1,@Busqueda NVARCHAR(200)=NULL,@Estado NVARCHAR(40)=NULL,@Confirmada BIT=NULL,@Cliente NVARCHAR(200)=NULL,@Tienda NVARCHAR(200)=NULL,@PendienteConfirmacion BIT=0,@PendienteFacturar BIT=0,
    @ClienteId BIGINT=NULL,@TiendaId BIGINT=NULL,@PendienteSubida BIT=0
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'OC_CLIENTE.CONSULTAR')
            THROW 51400,N'[HYT_PERMISO] No tiene permiso para esta operación documental.',1;
        IF @PendienteFacturar=1 AND NOT EXISTS(SELECT 1 FROM dbo.AspNetUserRoles AS rol INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId WHERE rol.UserId=@UsuarioId AND permiso.CodigoPermiso=N'FACTURADO.CONSULTAR')
            THROW 51400,N'[HYT_PERMISO] No tiene permiso para consultar facturación pendiente.',1;
        IF @Pagina<1 OR @Pagina>100000000 OR @Desde IS NULL OR @HastaExclusiva IS NULL OR @HastaExclusiva<=@Desde THROW 51420,N'[HYT_VALIDACION] Revisa rango de fechas y página.',1;
        SET @Busqueda=NULLIF(LTRIM(RTRIM(@Busqueda)),N'');
        DECLARE @Patron NVARCHAR(410)=N'%' + REPLACE(REPLACE(REPLACE(REPLACE(@Busqueda,N'~',N'~~'),N'%',N'~%'),N'_',N'~_'),N'[',N'~[') + N'%';
        SELECT documento.OrdenCompraId AS Id,documento.PresupuestoId AS PadreId,p.PresupuestoId,p.NumeroPresupuesto AS PresupuestoNumero,p.TipoAtencion,fuente.ClienteNombre,fuente.TiendaNombre,tienda.CentroSAPFICO AS TiendaCentroSAPFICO,
            CONVERT(NVARCHAR(100),documento.NumeroRegistroInterno) AS NumeroInterno,documento.NumeroOCCliente AS NumeroDocumento,documento.Posicion,flujo.Estado,documento.FechaEmisionOC AS FechaDocumento,documento.FechaRecepcionOC,documento.FechaSubidaPlataforma,
            fuente.CodigoMoneda,fuente.Subtotal AS Importe,
            emitido.ComprobanteId,emitido.NumeroComprobante,
            documento.FechaRegistro,creador.Nombres AS UsuarioRegistro,documento.FechaActualizacion,editor.Nombres AS UsuarioActualizacion,CONVERT(BINARY(8),documento.VersionFila) AS VersionFila,
            CONVERT(BINARY(8),p.VersionFila) AS VersionPadre,(SELECT COUNT_BIG(1) FROM dbo.OrdenCompraArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId AND archivo.Retirado=0 WHERE vinculo.OrdenCompraId=documento.OrdenCompraId) AS Adjuntos,(SELECT MIN(archivo.ArchivoId) FROM dbo.OrdenCompraArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId AND archivo.Retirado=0 WHERE vinculo.OrdenCompraId=documento.OrdenCompraId) AS PrimerArchivoId,
            ejecucion.EjecucionId,
            guiaActual.GuiaVigente,subida.PendienteSubida,
            guia.GuiaId,guia.NumeroActa AS NumeroGuia,
            (SELECT COUNT_BIG(1) FROM dbo.GuiaArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId AND archivo.Retirado=0 WHERE vinculo.GuiaId=guia.GuiaId) AS AdjuntosGuia,
            confirmacion.ConfirmacionId,confirmacion.NumeroConfirmacion,confirmacion.FechaConfirmacion,
            (SELECT COUNT_BIG(1) FROM dbo.ConfirmacionArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId AND archivo.Retirado=0 WHERE vinculo.ConfirmacionId=confirmacion.ConfirmacionId) AS AdjuntosConfirmacion,(SELECT referencia.FechaDocumento,referencia.CodigoTipoDocumento,referencia.Serie,referencia.NumeroDocumento,referencia.FechaRegistro,autor.Nombres AS UsuarioRegistro FROM dbo.ReferenciaComprobanteExterno AS referencia INNER JOIN dbo.AspNetUsers AS autor ON autor.Id=referencia.UsuarioRegistro WHERE referencia.OrdenCompraId=documento.OrdenCompraId AND referencia.Vigente=1 AND EXISTS(SELECT 1 FROM dbo.AspNetUserRoles AS rol INNER JOIN dbo.RolPermiso AS permisoFactura ON permisoFactura.RoleId=rol.RoleId WHERE rol.UserId=@UsuarioId AND permisoFactura.CodigoPermiso=N'FACTURADO.CONSULTAR') FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES) AS Facturado
        INTO #Pagina FROM dbo.OrdenCompraCliente AS documento
        INNER JOIN dbo.Presupuesto AS p ON p.PresupuestoId=documento.PresupuestoId INNER JOIN dbo.PresupuestoRevision AS fuente ON fuente.RevisionId=documento.RevisionId LEFT JOIN dbo.ConfirmacionFacturacion AS confirmacion ON confirmacion.OrdenCompraId=documento.OrdenCompraId AND confirmacion.Vigente=1
        LEFT JOIN dbo.Ejecucion AS ejecucion ON ejecucion.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.ReferenciaComprobanteExterno AS vigente ON vigente.OrdenCompraId=documento.OrdenCompraId AND vigente.Vigente=1
        CROSS APPLY dbo.fn_OrdenCompraCliente_Estado(documento.Estado,ejecucion.Estado,ejecucion.FechaTerminoReal,confirmacion.ConfirmacionId,vigente.ReferenciaId) AS flujo
        CROSS APPLY (VALUES(CONVERT(BIT,CASE WHEN EXISTS(
            SELECT 1 FROM dbo.GuiaConformidad AS g WHERE g.PresupuestoId=p.PresupuestoId AND g.Estado<>N'ANULADA'
        ) THEN 1 ELSE 0 END))) AS guiaActual(GuiaVigente)
        CROSS APPLY (VALUES(CONVERT(BIT,CASE
            WHEN flujo.Estado=N'EJECUTADO' AND guiaActual.GuiaVigente=1 AND documento.FechaSubidaPlataforma IS NULL
            THEN 1 ELSE 0 END))) AS subida(PendienteSubida)
        OUTER APPLY
        (
            SELECT referencia.ComprobanteId,CONCAT(referencia.Serie,N'-',referencia.NumeroDocumento) AS NumeroComprobante
            FROM dbo.ReferenciaComprobanteExterno AS referencia
            WHERE referencia.OrdenCompraId=documento.OrdenCompraId AND referencia.Vigente=1
                AND referencia.ComprobanteId IS NOT NULL AND dbo.fn_HYTPermiso(@UsuarioId,N'FACTURADO.CONSULTAR')=1
        ) AS emitido
        LEFT JOIN dbo.GuiaConformidad AS guia ON guia.PresupuestoId=p.PresupuestoId AND EXISTS
            (SELECT 1 FROM dbo.AspNetUserRoles AS rolGuia INNER JOIN dbo.RolPermiso AS permisoGuia ON permisoGuia.RoleId=rolGuia.RoleId WHERE rolGuia.UserId=@UsuarioId AND permisoGuia.CodigoPermiso=N'GUIAS.CONSULTAR')
        LEFT JOIN dbo.Tienda AS tienda ON tienda.TiendaId=p.TiendaId
        INNER JOIN dbo.AspNetUsers AS creador ON creador.Id=documento.UsuarioRegistro
        LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id=documento.UsuarioActualizacion
        WHERE documento.FechaRegistro>=@Desde AND documento.FechaRegistro<@HastaExclusiva
            AND (@ClienteId IS NULL OR p.ClienteId=@ClienteId) AND (@TiendaId IS NULL OR p.TiendaId=@TiendaId)
            AND (@Cliente IS NULL OR fuente.ClienteNombre LIKE N'%'+@Cliente+N'%') AND (@Tienda IS NULL OR fuente.TiendaNombre LIKE N'%'+@Tienda+N'%')
            AND (@Busqueda IS NULL OR CONVERT(NVARCHAR(100),documento.NumeroRegistroInterno) LIKE @Patron ESCAPE N'~' OR documento.NumeroOCCliente LIKE @Patron ESCAPE N'~' OR documento.Posicion LIKE @Patron ESCAPE N'~' OR p.NumeroPresupuesto LIKE @Patron ESCAPE N'~' OR fuente.ClienteNombre LIKE @Patron ESCAPE N'~' OR fuente.TiendaNombre LIKE @Patron ESCAPE N'~')
            AND (@Confirmada IS NULL OR (@Confirmada=1 AND confirmacion.ConfirmacionId IS NOT NULL) OR (@Confirmada=0 AND confirmacion.ConfirmacionId IS NULL))
            AND (@PendienteSubida=0 OR subida.PendienteSubida=1)
            AND (@PendienteConfirmacion=0 OR confirmacion.ConfirmacionId IS NULL)
            AND (@PendienteFacturar=0 OR (vigente.ReferenciaId IS NULL AND documento.Estado<>N'CANCELADA'));
        SELECT (SELECT pagina.Id,pagina.PadreId,pagina.PresupuestoId,pagina.PresupuestoNumero,pagina.TipoAtencion,pagina.ClienteNombre,pagina.TiendaNombre,pagina.TiendaCentroSAPFICO,pagina.NumeroInterno,pagina.NumeroDocumento,pagina.Posicion,
            pagina.Estado,pagina.FechaDocumento,pagina.CodigoMoneda,pagina.Importe,pagina.FechaRegistro,pagina.UsuarioRegistro,pagina.FechaActualizacion,pagina.UsuarioActualizacion,pagina.VersionFila,pagina.VersionPadre,pagina.Adjuntos,pagina.PrimerArchivoId,
            pagina.EjecucionId,pagina.GuiaVigente,pagina.GuiaId,pagina.NumeroGuia,pagina.AdjuntosGuia,pagina.ConfirmacionId,pagina.NumeroConfirmacion,pagina.FechaConfirmacion,pagina.AdjuntosConfirmacion,pagina.ComprobanteId,pagina.NumeroComprobante,pagina.FechaRecepcionOC,pagina.FechaSubidaPlataforma,pagina.PendienteSubida,JSON_QUERY(pagina.Facturado) AS Facturado
            FROM #Pagina AS pagina WHERE (@Estado IS NULL OR pagina.Estado=@Estado) ORDER BY pagina.FechaRegistro DESC,pagina.Id DESC OFFSET (CONVERT(BIGINT,@Pagina)-1)*20 ROWS FETCH NEXT 20 ROWS ONLY FOR JSON PATH,INCLUDE_NULL_VALUES) AS Datos;
        SELECT COUNT_BIG(1) AS Total FROM #Pagina AS pagina WHERE (@Estado IS NULL OR pagina.Estado=@Estado);
        SELECT pagina.Estado,COUNT_BIG(1) AS Cantidad FROM #Pagina AS pagina GROUP BY pagina.Estado;
        DROP TABLE #Pagina;
    END TRY
    BEGIN CATCH
        IF OBJECT_ID(N'tempdb..#Pagina') IS NOT NULL DROP TABLE #Pagina;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_SeguimientoOC_MarcarSubida.sql
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Aplica y audita la fecha de subida a las OC elegidas en una sola transacción.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_SeguimientoOC_MarcarSubida
    @UsuarioId NVARCHAR(128),
    @Fecha DATE,
    @Seleccion NVARCHAR(MAX)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT=0;

    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,N'OC_CLIENTE.CONSULTAR')=0 OR dbo.fn_HYTPermiso(@UsuarioId,N'OC_CLIENTE.MODIFICAR')=0
            THROW 51400,N'[HYT_PERMISO] No tiene permiso para modificar la fecha de subida de OC.',1;
        IF @@TRANCOUNT<>0
            THROW 51402,N'[HYT_VALIDACION] La operación administra su transacción.',1;
        IF @Fecha IS NULL OR ISNULL(ISJSON(@Seleccion,ARRAY),0)<>1
            THROW 51407,N'[HYT_VALIDACION] Indica la fecha y selecciona las órdenes de compra.',1;

        DECLARE @Solicitadas TABLE (Id BIGINT NULL,VersionHex VARCHAR(128) NULL);
        INSERT INTO @Solicitadas (Id,VersionHex)
        SELECT opcion.Id,opcion.VersionHex
        FROM OPENJSON(@Seleccion) WITH (Id BIGINT '$.Id',VersionHex VARCHAR(128) '$.Version') AS opcion;

        DECLARE @Cantidad INT=(SELECT COUNT(1) FROM @Solicitadas);
        IF @Cantidad NOT BETWEEN 1 AND 500
            OR EXISTS(SELECT 1 FROM @Solicitadas AS opcion WHERE opcion.Id IS NULL OR opcion.Id<=0
                OR ISNULL(LEN(opcion.VersionHex),0)<>16 OR TRY_CONVERT(BINARY(8),opcion.VersionHex,2) IS NULL)
            OR @Cantidad<>(SELECT COUNT(DISTINCT opcion.Id) FROM @Solicitadas AS opcion)
            THROW 51407,N'[HYT_VALIDACION] Selecciona entre 1 y 500 órdenes de compra válidas.',1;

        DECLARE @Cambios TABLE (Id BIGINT PRIMARY KEY,FechaAnterior DATE NULL);
        BEGIN TRANSACTION;
        SET @Propia=1;

        IF EXISTS
        (
            SELECT 1
            FROM @Solicitadas AS opcion
            LEFT JOIN dbo.OrdenCompraCliente AS oc WITH (UPDLOCK,HOLDLOCK) ON oc.OrdenCompraId=opcion.Id
            WHERE oc.OrdenCompraId IS NULL OR
              (oc.FechaSubidaPlataforma IS DISTINCT FROM @Fecha AND oc.VersionFila<>CONVERT(BINARY(8),opcion.VersionHex,2))
        )
            THROW 51411,N'[HYT_CONCURRENCIA] Una orden cambió. Vuelve a abrir el listado y revisa la selección.',1;

        UPDATE oc
            SET FechaSubidaPlataforma=@Fecha, FechaActualizacion=SYSUTCDATETIME(), UsuarioActualizacion=@UsuarioId
        OUTPUT inserted.OrdenCompraId,deleted.FechaSubidaPlataforma INTO @Cambios (Id,FechaAnterior)
        FROM dbo.OrdenCompraCliente AS oc
        INNER JOIN @Solicitadas AS opcion ON opcion.Id=oc.OrdenCompraId
        WHERE oc.FechaSubidaPlataforma IS DISTINCT FROM @Fecha;

        DECLARE @Correlacion UNIQUEIDENTIFIER=NEWID(),@Id BIGINT,@Anterior DATE,@Registro NVARCHAR(100),@Detalle NVARCHAR(MAX);
        DECLARE cambios CURSOR LOCAL FAST_FORWARD FOR SELECT cambio.Id,cambio.FechaAnterior FROM @Cambios AS cambio;
        OPEN cambios;
        FETCH NEXT FROM cambios INTO @Id,@Anterior;
        WHILE @@FETCH_STATUS=0
        BEGIN
            SET @Registro=CONVERT(NVARCHAR(100),@Id);
            SET @Detalle=(SELECT @Anterior AS FechaAnterior,@Fecha AS FechaNueva FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES);
            EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@Correlacion,N'OrdenCompraCliente',@Registro,N'MARCAR_SUBIDA_PLATAFORMA',
                @FechaEvento=@Fecha,@CambiosJson=@Detalle;
            FETCH NEXT FROM cambios INTO @Id,@Anterior;
        END;
        CLOSE cambios;
        DEALLOCATE cambios;

        COMMIT TRANSACTION;
        SET @Propia=0;
        SELECT COUNT(1) AS Actualizadas FROM @Cambios;
    END TRY
    BEGIN CATCH
        IF @Propia=1 AND XACT_STATE()<>0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_SeguimientoGUIA_Guardar.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Excluye los presupuestos eliminados.
-- Firma: FRANCO LARA | Create date: 09/12/2026 | Guarda la guía sin cambiar el estado de aceptación del presupuesto.
-- Firma: FRANCO LARA | Create date: 04/12/2026 | Permite guardar guía en Registrado y reserva la aceptación automática hasta confirmar el envío.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Exige envío previo en el alta documental y conserva expedientes aceptados antes del cambio. Admite PDF, PNG y JPG en los adjuntos de Guía.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Guarda Guia (Acta de conformidad) con idempotencia, concurrencia, archivos y auditoría.
-- =============================================
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   06/11/2026
-- Description:   Aceptación automática auditada al crear GUIA, atómica con el documento; elimina aprobación previa; adjuntos por carpeta y número de documento. Guía sin flujo de estados.
-- =============================================
-- Firma: FRANCO LARA | Create date: 07/11/2026 | Distingue entre permisos de registro y edición del documento.
-- Firma: FRANCO LARA | Create date: 10/11/2026 | Permite cambios exclusivos de adjuntos en expedientes facturados.
USE [SistemaWebHYT];
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
CREATE OR ALTER PROCEDURE dbo.spu_SeguimientoGUIA_Guardar
    @UsuarioId NVARCHAR(128),@CorrelacionId UNIQUEIDENTIFIER,@PadreId BIGINT,@VersionPadre BINARY(8),@Datos NVARCHAR(MAX),
    @Id BIGINT=NULL,@VersionOriginal BINARY(8)=NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT=0;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,CASE WHEN @Id IS NULL THEN N'GUIAS.CREAR' ELSE N'GUIAS.MODIFICAR' END) = 0
            THROW 51700,N'[HYT_PERMISO] No tiene permiso para esta acción.',1;
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'GUIAS.EDITAR')
            THROW 51400,N'[HYT_PERMISO] No tiene permiso para esta operación documental.',1;
        IF @@TRANCOUNT<>0 THROW 51402,N'[HYT_VALIDACION] La operación administra su transacción.',1;
        IF @CorrelacionId IS NULL OR @CorrelacionId='00000000-0000-0000-0000-000000000000' OR @PadreId IS NULL OR @PadreId<=0 OR @Datos IS NULL OR ISJSON(@Datos)<>1 OR LEFT(LTRIM(@Datos),1)<>N'{'
            THROW 51403,N'[HYT_VALIDACION] Datos o identificador de operación no válidos.',1;
        DECLARE @Motivo NVARCHAR(1000)=NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos,N'$.MotivoCambio'))),N'');
        IF @Id IS NOT NULL AND @Motivo IS NULL THROW 51404,N'[HYT_VALIDACION] Indica el motivo de la modificación.',1;
        IF LEN(JSON_VALUE(@Datos,N'$.MotivoCambio'))>1000 THROW 51404,N'[HYT_VALIDACION] El motivo admite hasta 1000 caracteres.',1;
        IF NULLIF(JSON_VALUE(@Datos,N'$.FechaActa'),N'') IS NOT NULL AND TRY_CONVERT(DATE,NULLIF(JSON_VALUE(@Datos,N'$.FechaActa'),N'')) IS NULL THROW 51406,N'[HYT_VALIDACION] Formato no válido: FechaActa.',1;
        IF LEN(JSON_VALUE(@Datos,N'$.FechaActa'))>10 THROW 51406,N'[HYT_VALIDACION] Usa una fecha sin hora: FechaActa.',1;
        DECLARE @FechaActa DATE=TRY_CONVERT(DATE,NULLIF(JSON_VALUE(@Datos,N'$.FechaActa'),N''));
        IF @FechaActa IS NULL THROW 51407,N'[HYT_VALIDACION] Dato obligatorio: FechaActa.',1;
        IF EXISTS (SELECT 1 FROM OPENJSON(@Datos) AS campo WHERE campo.[key]=N'NumeroActa' AND LEN(campo.value)>100) THROW 51405,N'[HYT_VALIDACION] Texto demasiado largo: NumeroActa.',1;
        DECLARE @NumeroActa NVARCHAR(100)=NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos,N'$.NumeroActa'))),N'');
        IF @NumeroActa IS NULL THROW 51407,N'[HYT_VALIDACION] Dato obligatorio: NumeroActa.',1;
        IF EXISTS (SELECT 1 FROM OPENJSON(@Datos) AS campo WHERE campo.[key]=N'Observacion' AND LEN(campo.value)>2000) THROW 51405,N'[HYT_VALIDACION] Texto demasiado largo: Observacion.',1;
        DECLARE @Observacion NVARCHAR(2000)=NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos,N'$.Observacion'))),N'');
        DECLARE @TipoOperacion NVARCHAR(40)=N'GUIA_GUARDAR',@Huella CHAR(64)=CONVERT(CHAR(64),HASHBYTES('SHA2_256',CONVERT(VARBINARY(MAX),CONCAT(CONVERT(NVARCHAR(MAX),N'GUIA_GUARDAR|'),@PadreId,N'|',COALESCE(@Id,0),N'|',CONVERT(NVARCHAR(16),@VersionOriginal,2),N'|',CONVERT(NVARCHAR(16),@VersionPadre,2),N'|',@Datos))),2);
        BEGIN TRANSACTION;
        SET @Propia=1;
        DECLARE @Resultado BIGINT,@ArchivoId BIGINT,@ActorAnterior NVARCHAR(128),@HuellaAnterior CHAR(64),@TipoAnterior NVARCHAR(40),@PadreAnterior BIGINT;
        SELECT @Resultado=operacion.RegistroId,@ArchivoId=operacion.ArchivoId,@ActorAnterior=operacion.UsuarioId,@HuellaAnterior=operacion.Huella,@TipoAnterior=operacion.TipoOperacion,@PadreAnterior=operacion.PadreId
        FROM dbo.DocumentoOperacion AS operacion WITH (UPDLOCK,HOLDLOCK) WHERE operacion.OperacionId=@CorrelacionId;
        IF @Resultado IS NOT NULL
        BEGIN
            IF @ActorAnterior<>@UsuarioId OR @HuellaAnterior<>@Huella OR @TipoAnterior<>@TipoOperacion OR @PadreAnterior<>@PadreId
                THROW 51409,N'[HYT_VALIDACION] Este identificador de operación ya se usó con otros datos. Vuelve a abrir el formulario.',1;
            COMMIT TRANSACTION;
            SELECT @Resultado AS Id,@ArchivoId AS ArchivoId;
            RETURN;
        END;
        DECLARE @PresupuestoId BIGINT,@TipoAtencion NVARCHAR(20),@EstadoPresupuesto NVARCHAR(20),@FechaEnvio DATE,@Moneda NVARCHAR(3),@Estado NVARCHAR(40)=N'REGISTRADA',@Anterior NVARCHAR(MAX),@Nuevo NVARCHAR(MAX);
        SET @PresupuestoId=@PadreId;
        SELECT @TipoAtencion=p.TipoAtencion FROM dbo.Presupuesto AS p WITH (UPDLOCK,HOLDLOCK) WHERE p.FechaEliminacion IS NULL AND p.PresupuestoId=@PresupuestoId;
        IF @TipoAtencion IS NULL THROW 51410,N'[HYT_VALIDACION] El presupuesto no existe.',1;
        IF NOT EXISTS (SELECT 1 FROM dbo.Presupuesto AS p WHERE p.PresupuestoId=@PadreId AND p.VersionFila=@VersionPadre)
            THROW 51411,N'[HYT_CONCURRENCIA] El presupuesto cambió. Vuelve a consultarlo.',1;
        SELECT TOP (1) @EstadoPresupuesto=r.Estado,@FechaEnvio=r.FechaEnvio FROM dbo.PresupuestoRevision AS r WITH (HOLDLOCK) WHERE r.PresupuestoId=@PresupuestoId ORDER BY r.NumeroRevision DESC;
        IF @EstadoPresupuesto IS NULL OR @EstadoPresupuesto=N'CANCELADO' THROW 51412,N'[HYT_VALIDACION] El presupuesto no admite este registro.',1;
        IF @Id IS NOT NULL
        BEGIN
            SELECT @Anterior=(SELECT documento.FechaActa, documento.NumeroActa, documento.Observacion, documento.FechaAceptacion, documento.RepresentanteCliente, documento.Estado FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES),@Estado=documento.Estado
            FROM dbo.GuiaConformidad AS documento WITH (UPDLOCK,HOLDLOCK) WHERE documento.GuiaId=@Id AND documento.PresupuestoId=@PadreId AND documento.VersionFila=@VersionOriginal;
            IF @Anterior IS NULL THROW 51411,N'[HYT_CONCURRENCIA] El registro cambió o no pertenece al expediente. Vuelve a consultarlo.',1;
        END;
        IF EXISTS (SELECT 1 FROM dbo.OrdenCompraCliente AS oc INNER JOIN dbo.ReferenciaComprobanteExterno AS referencia ON referencia.OrdenCompraId=oc.OrdenCompraId AND referencia.Vigente=1 WHERE oc.PresupuestoId=@PresupuestoId)
            AND (@Id IS NULL
                OR (JSON_QUERY(@Datos,N'$.Adjunto') IS NULL
                    AND NOT EXISTS (SELECT 1 FROM OPENJSON(JSON_QUERY(@Datos,N'$.RetirarAdjuntos'))))
                OR @FechaActa IS DISTINCT FROM TRY_CONVERT(DATE,JSON_VALUE(@Anterior,N'$.FechaActa'))
                OR @NumeroActa IS DISTINCT FROM JSON_VALUE(@Anterior,N'$.NumeroActa')
                OR @Observacion IS DISTINCT FROM JSON_VALUE(@Anterior,N'$.Observacion'))
            THROW 51412,N'[HYT_VALIDACION] En un expediente facturado solo puedes agregar o retirar adjuntos. Retira el marcado facturado para cambiar otros datos.',1;
        IF @Id IS NULL AND EXISTS (SELECT 1 FROM dbo.GuiaConformidad AS documento WITH (UPDLOCK,HOLDLOCK) WHERE documento.PresupuestoId=@PadreId) THROW 51413,N'[HYT_VALIDACION] Ya existe este registro. Ábrelo para consultar o modificar.',1;
        IF @Id IS NULL AND @FechaEnvio IS NULL AND @EstadoPresupuesto NOT IN (N'BORRADOR',N'OBSERVADO')
            AND NOT (@EstadoPresupuesto=N'APROBADO' AND EXISTS (
                SELECT 1 FROM dbo.OrdenCompraCliente AS oc WHERE oc.PresupuestoId=@PadreId AND oc.Estado<>N'CANCELADA'))
            THROW 51416,N'[HYT_VALIDACION] Marca el presupuesto como Enviada e indica la fecha de envío antes de registrar la guía.',1;
        IF @Id IS NULL
        BEGIN
            INSERT INTO dbo.GuiaConformidad (FechaActa,NumeroActa,Observacion,PresupuestoId,UsuarioRegistro) VALUES (@FechaActa,@NumeroActa,@Observacion,@PadreId,@UsuarioId);
            SET @Id=CONVERT(BIGINT,SCOPE_IDENTITY());
        END
        ELSE UPDATE dbo.GuiaConformidad SET FechaActa=@FechaActa,NumeroActa=@NumeroActa,Observacion=@Observacion,FechaActualizacion=SYSUTCDATETIME(),UsuarioActualizacion=@UsuarioId WHERE GuiaId=@Id;
        DECLARE @ArchivoJson NVARCHAR(MAX)=JSON_QUERY(@Datos,N'$.Adjunto'),@Retirados NVARCHAR(MAX)=COALESCE(JSON_QUERY(@Datos,N'$.RetirarAdjuntos'),N'[]');
        IF LEFT(LTRIM(@Retirados),1)<>N'[' THROW 51418,N'[HYT_VALIDACION] Selección de adjuntos no válida.',1;
        IF EXISTS (SELECT 1 FROM OPENJSON(@Retirados) AS entrada WHERE entrada.type<>2 OR TRY_CONVERT(BIGINT,entrada.value) IS NULL OR NOT EXISTS (SELECT 1 FROM dbo.GuiaArchivo AS vinculo WHERE vinculo.GuiaId=@Id AND vinculo.ArchivoId=TRY_CONVERT(BIGINT,entrada.value)))
            THROW 51418,N'[HYT_VALIDACION] Un adjunto no pertenece a este documento.',1;
        IF @Motivo IS NULL AND EXISTS (SELECT 1 FROM OPENJSON(@Retirados)) THROW 51418,N'[HYT_VALIDACION] Indica el motivo del retiro de adjuntos.',1;
        DECLARE @ArchivosRetirados TABLE (ArchivoId BIGINT NOT NULL,NombreOriginal NVARCHAR(255) NOT NULL);
        UPDATE archivo SET Retirado=1,FechaActualizacion=SYSUTCDATETIME(),UsuarioActualizacion=@UsuarioId
        OUTPUT inserted.ArchivoId,inserted.NombreOriginal INTO @ArchivosRetirados (ArchivoId,NombreOriginal)
        FROM dbo.ArchivoAdjunto AS archivo INNER JOIN dbo.GuiaArchivo AS vinculo ON vinculo.ArchivoId=archivo.ArchivoId AND vinculo.GuiaId=@Id
        WHERE archivo.Retirado=0 AND EXISTS (SELECT 1 FROM OPENJSON(@Retirados) AS entrada WHERE TRY_CONVERT(BIGINT,entrada.value)=archivo.ArchivoId);
        INSERT INTO dbo.EventoAuditoria (CorrelacionId,Entidad,RegistroId,Accion,EstadoAnterior,EstadoNuevo,UsuarioId,Motivo,CambiosJson)
        SELECT @CorrelacionId,N'ArchivoAdjunto',CONVERT(NVARCHAR(100),retirado.ArchivoId),N'RETIRAR',N'VIGENTE',N'RETIRADO',@UsuarioId,@Motivo,
            (SELECT retirado.NombreOriginal AS NombreOriginal FOR JSON PATH,WITHOUT_ARRAY_WRAPPER)
        FROM @ArchivosRetirados AS retirado;
        IF @ArchivoJson IS NOT NULL
        BEGIN
            DECLARE @Nombre NVARCHAR(255)=JSON_VALUE(@ArchivoJson,N'$.NombreOriginal'),@Clave NVARCHAR(500)=JSON_VALUE(@ArchivoJson,N'$.ClaveAlmacenamiento'),@TipoContenido NVARCHAR(150)=JSON_VALUE(@ArchivoJson,N'$.TipoContenido'),
                @Tamano BIGINT=TRY_CONVERT(BIGINT,JSON_VALUE(@ArchivoJson,N'$.TamanoBytes')),@SHA CHAR(64)=JSON_VALUE(@ArchivoJson,N'$.SHA256'),@Extension NVARCHAR(5);
            SET @Extension=CASE @TipoContenido WHEN N'application/pdf' THEN N'.pdf' WHEN N'image/png' THEN N'.png' WHEN N'image/jpeg' THEN N'.jpg' END;
            IF NULLIF(@Nombre,N'') IS NULL OR @Tamano IS NULL OR @Tamano<=0 OR @Tamano>15728640 OR @Extension IS NULL OR LEN(JSON_VALUE(@ArchivoJson,N'$.NombreOriginal'))>255
                OR LEN(JSON_VALUE(@ArchivoJson,N'$.SHA256'))<>64 OR @SHA LIKE '%[^0-9a-fA-F]%' OR @SHA IS NULL OR @Clave IS NULL OR (@Clave COLLATE Latin1_General_100_BIN2<>LOWER(REPLACE(CONVERT(NVARCHAR(36),@CorrelacionId),N'-',N''))+@Extension AND @Clave COLLATE Latin1_General_100_BIN2<>N'Guia/'+dbo.fn_ArchivoSegmento(@NumeroActa)+N'/'+LOWER(REPLACE(CONVERT(NVARCHAR(36),@CorrelacionId),N'-',N''))+@Extension)
                THROW 51419,N'[HYT_VALIDACION] Metadatos del adjunto no válidos.',1;
            INSERT INTO dbo.ArchivoAdjunto (NombreOriginal,ClaveAlmacenamiento,TipoContenido,TamanoBytes,SHA256,UsuarioRegistro)
            VALUES (@Nombre,@Clave,@TipoContenido,@Tamano,@SHA,@UsuarioId);
            SET @ArchivoId=CONVERT(BIGINT,SCOPE_IDENTITY());
            INSERT INTO dbo.GuiaArchivo (GuiaId,ArchivoId) VALUES (@Id,@ArchivoId);
            DECLARE @RegistroArchivo NVARCHAR(100)=CONVERT(NVARCHAR(100),@ArchivoId),@DetalleArchivo NVARCHAR(MAX)=(SELECT @Nombre AS NombreOriginal,@TipoContenido AS TipoContenido,@Tamano AS TamanoBytes,@SHA AS SHA256 FOR JSON PATH,WITHOUT_ARRAY_WRAPPER);
            EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@CorrelacionId,N'ArchivoAdjunto',@RegistroArchivo,N'CREAR',NULL,N'VIGENTE',NULL,NULL,@DetalleArchivo;
        END;
        SELECT @Nuevo=(SELECT actual.FechaActa, actual.NumeroActa, actual.Observacion, actual.FechaAceptacion, actual.RepresentanteCliente, actual.Estado FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES) FROM dbo.GuiaConformidad AS actual WHERE actual.GuiaId=@Id;
        DECLARE @Cambios NVARCHAR(MAX)=(SELECT JSON_QUERY(@Anterior) AS Anterior,JSON_QUERY(@Nuevo) AS Nuevo,@ArchivoId AS ArchivoAgregado,JSON_QUERY(JSON_QUERY(@Datos,N'$.RetirarAdjuntos')) AS ArchivosRetirados FOR JSON PATH,WITHOUT_ARRAY_WRAPPER),
            @Registro NVARCHAR(100)=CONVERT(NVARCHAR(100),@Id),@Accion NVARCHAR(60)=CASE WHEN @Anterior IS NULL THEN N'CREAR' ELSE N'ACTUALIZAR' END;
        DECLARE @EstadoAnterior NVARCHAR(40)=CASE WHEN @Anterior IS NULL THEN NULL ELSE @Estado END;
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@CorrelacionId,N'GuiaConformidad',@Registro,@Accion,@EstadoAnterior,@Estado,NULL,@Motivo,@Cambios;
        UPDATE dbo.Presupuesto SET FechaActualizacion=SYSUTCDATETIME(),UsuarioActualizacion=@UsuarioId WHERE PresupuestoId=@PresupuestoId;
        INSERT INTO dbo.DocumentoOperacion (OperacionId,TipoOperacion,PadreId,RegistroId,ArchivoId,Huella,UsuarioId)
        VALUES (@CorrelacionId,@TipoOperacion,@PadreId,@Id,@ArchivoId,@Huella,@UsuarioId);
        COMMIT TRANSACTION;
        SELECT @Id AS Id,@ArchivoId AS ArchivoId;
    END TRY
    BEGIN CATCH
        IF @Propia=1 AND XACT_STATE()<>0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_SeguimientoGUIA_Obtener.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Excluye los presupuestos eliminados.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Presenta el estado comercial del presupuesto en la ficha documental.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Consulta Guia (Acta de conformidad), contexto, adjuntos e historial paginado.
-- =============================================
-- Firma: FRANCO LARA | Create date: 06/11/2026 | Numeración visible del presupuesto por año/mes de registro en Lima y correlativo mensual.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_SeguimientoGUIA_Obtener
    @UsuarioId NVARCHAR(128),@Id BIGINT=NULL,@PadreId BIGINT=NULL,@PaginaAuditoria INT=1
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'GUIAS.CONSULTAR')
            THROW 51400,N'[HYT_PERMISO] No tiene permiso para esta operación documental.',1;
        IF @PaginaAuditoria<1 OR @PaginaAuditoria>100000000 THROW 51420,N'[HYT_VALIDACION] Página no válida.',1;
        IF @Id IS NULL AND @PadreId IS NULL THROW 51420,N'[HYT_VALIDACION] Selecciona el expediente.',1;
        DECLARE @PadreReal BIGINT;
        IF @Id IS NOT NULL SELECT @PadreReal=documento.PresupuestoId FROM dbo.GuiaConformidad AS documento WHERE documento.GuiaId=@Id;
        IF @Id IS NOT NULL AND (@PadreReal IS NULL OR (@PadreId IS NOT NULL AND @PadreId<>@PadreReal)) THROW 51420,N'[HYT_VALIDACION] El registro no pertenece al expediente.',1;
        IF @Id IS NOT NULL SET @PadreId=@PadreReal;
        ELSE SELECT @Id=documento.GuiaId FROM dbo.GuiaConformidad AS documento WHERE documento.PresupuestoId=@PadreId;
        DECLARE @PresupuestoId BIGINT;
        SET @PresupuestoId=@PadreId;
        SELECT (SELECT N'GUIA' AS Tipo,@PadreId AS PadreId,p.PresupuestoId,p.NumeroPresupuesto AS PresupuestoNumero,p.TipoAtencion,p.ClienteId,p.TiendaId,
            fuente.RevisionId AS RevisionPresupuestoId,fuente.NumeroRevision,fuente.ClienteNombre,fuente.TiendaNombre,flujo.Estado AS EstadoPresupuesto,fuente.CodigoMoneda,fuente.Total AS TotalPresupuesto,
            p.VersionFila AS VersionPadre,oc.OrdenCompraId,oc.NumeroRegistroInterno AS NumeroInternoOC,oc.NumeroOCCliente,oc.Estado AS EstadoOC,
            guia.GuiaId,guia.NumeroActa,guia.Estado AS EstadoGuia,ejecucion.EjecucionId,ejecucion.Estado AS EstadoEjecucion,
            confirmacion.ConfirmacionId,confirmacion.NumeroConfirmacion,confirmacion.FechaConfirmacion,
            JSON_QUERY((SELECT documento.GuiaId, documento.PresupuestoId, documento.FechaActa, documento.NumeroActa, documento.Observacion, documento.FechaAceptacion, documento.RepresentanteCliente, documento.Estado, documento.FechaRegistro, documento.FechaActualizacion, documento.VersionFila,creador.Nombres AS UsuarioRegistro,editor.Nombres AS UsuarioActualizacion,documento.Estado AS EstadoDocumento
                FROM dbo.GuiaConformidad AS documento INNER JOIN dbo.AspNetUsers AS creador ON creador.Id=documento.UsuarioRegistro
                LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id=documento.UsuarioActualizacion WHERE documento.GuiaId=@Id FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES)) AS Documento,
            JSON_QUERY((SELECT r.RevisionId,r.NumeroRevision,r.FechaEmision,r.CodigoMoneda,r.Total,r.Estado FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=p.PresupuestoId ORDER BY r.NumeroRevision DESC FOR JSON PATH,INCLUDE_NULL_VALUES)) AS Revisiones,
            JSON_QUERY((SELECT anterior.ConfirmacionId,anterior.NumeroConfirmacion,anterior.FechaConfirmacion,anterior.Vigente FROM dbo.ConfirmacionFacturacion AS anterior WHERE anterior.OrdenCompraId=oc.OrdenCompraId ORDER BY anterior.ConfirmacionId DESC FOR JSON PATH,INCLUDE_NULL_VALUES)) AS Confirmaciones,
            JSON_QUERY((SELECT archivo.ArchivoId,archivo.NombreOriginal,archivo.TipoContenido,archivo.TamanoBytes,archivo.SHA256,archivo.Retirado,archivo.FechaRegistro,usuario.Nombres AS UsuarioRegistro,archivo.VersionFila
                FROM dbo.GuiaArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId
                INNER JOIN dbo.AspNetUsers AS usuario ON usuario.Id=archivo.UsuarioRegistro WHERE vinculo.GuiaId=@Id ORDER BY archivo.ArchivoId FOR JSON PATH,INCLUDE_NULL_VALUES)) AS Adjuntos
        FROM dbo.Presupuesto AS p
        OUTER APPLY (SELECT TOP (1) r.RevisionId,r.NumeroRevision,r.ClienteNombre,r.TiendaNombre,r.Estado,r.FechaEnvio,r.CodigoMoneda,r.Total FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=p.PresupuestoId ORDER BY r.NumeroRevision DESC) AS fuente
        CROSS APPLY dbo.fn_Presupuesto_Estado(p.PresupuestoId,fuente.Estado,fuente.FechaEnvio) AS flujo
        LEFT JOIN dbo.OrdenCompraCliente AS oc ON oc.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.GuiaConformidad AS guia ON guia.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.Ejecucion AS ejecucion ON ejecucion.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.ConfirmacionFacturacion AS confirmacion ON confirmacion.OrdenCompraId=oc.OrdenCompraId AND confirmacion.Vigente=1
        WHERE p.FechaEliminacion IS NULL AND p.PresupuestoId=@PresupuestoId FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES) AS Datos;
        SELECT evento.EventoId,evento.Accion,evento.EstadoAnterior,evento.EstadoNuevo,evento.FechaRegistro,evento.FechaEvento,usuario.Nombres AS Usuario,evento.Motivo,evento.CambiosJson
        FROM dbo.EventoAuditoria AS evento INNER JOIN dbo.AspNetUsers AS usuario ON usuario.Id=evento.UsuarioId
        WHERE evento.Entidad=N'GuiaConformidad' AND evento.RegistroId=CONVERT(NVARCHAR(100),@Id)
        ORDER BY evento.EventoId DESC OFFSET (CONVERT(BIGINT,@PaginaAuditoria)-1)*20 ROWS FETCH NEXT 20 ROWS ONLY;
        SELECT COUNT_BIG(1) AS Total FROM dbo.EventoAuditoria AS evento WHERE evento.Entidad=N'GuiaConformidad' AND evento.RegistroId=CONVERT(NVARCHAR(100),@Id);
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_SeguimientoGUIA_Listar.sql
-- Firma: FRANCO LARA | Create date: 12/12/2026 | Devuelve el FICO junto al nombre de tienda del presupuesto.
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Aplica filtros exactos por identificador de cliente y tienda antes de paginar y totalizar.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Lista Guia (Acta de conformidad) por fecha/búsqueda, adjuntos y confirmación; veinte por página.
-- =============================================
-- Firma: FRANCO LARA | Create date: 05/11/2026 | Filtros cliente y tienda conservados desde dashboard.
-- Firma: FRANCO LARA | Create date: 06/11/2026 | Numeración visible del presupuesto por año/mes de registro en Lima y correlativo mensual.
-- Firma: FRANCO LARA | Create date: 11/11/2026 | Incluye la OC vinculada al imprimir guías, con permiso de consulta.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_SeguimientoGUIA_Listar
    @UsuarioId NVARCHAR(128),@Desde DATETIME2(3),@HastaExclusiva DATETIME2(3),@Pagina INT=1,@Busqueda NVARCHAR(200)=NULL,@Estado NVARCHAR(40)=NULL,@Confirmada BIT=NULL,@Cliente NVARCHAR(200)=NULL,@Tienda NVARCHAR(200)=NULL,
    @ClienteId BIGINT=NULL,@TiendaId BIGINT=NULL
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'GUIAS.CONSULTAR')
            THROW 51400,N'[HYT_PERMISO] No tiene permiso para esta operación documental.',1;
        IF @Pagina<1 OR @Pagina>100000000 OR @Desde IS NULL OR @HastaExclusiva IS NULL OR @HastaExclusiva<=@Desde THROW 51420,N'[HYT_VALIDACION] Revisa rango de fechas y página.',1;
        SET @Busqueda=NULLIF(LTRIM(RTRIM(@Busqueda)),N'');
        DECLARE @Patron NVARCHAR(410)=N'%' + REPLACE(REPLACE(REPLACE(REPLACE(@Busqueda,N'~',N'~~'),N'%',N'~%'),N'_',N'~_'),N'[',N'~[') + N'%';
        SELECT documento.GuiaId AS Id,documento.PresupuestoId AS PadreId,p.PresupuestoId,p.NumeroPresupuesto AS PresupuestoNumero,p.TipoAtencion,fuente.ClienteNombre,fuente.TiendaNombre,tienda.CentroSAPFICO AS TiendaCentroSAPFICO,
            CONVERT(NVARCHAR(100),documento.NumeroActa) AS NumeroInterno,CONVERT(NVARCHAR(100),documento.NumeroActa) AS NumeroDocumento,documento.Estado AS Estado,documento.FechaActa AS FechaDocumento,
            fuente.CodigoMoneda,CONVERT(DECIMAL(19,2),NULL) AS Importe,
            documento.FechaRegistro,creador.Nombres AS UsuarioRegistro,documento.FechaActualizacion,editor.Nombres AS UsuarioActualizacion,CONVERT(BINARY(8),documento.VersionFila) AS VersionFila,
            CONVERT(BINARY(8),p.VersionFila) AS VersionPadre,(SELECT COUNT_BIG(1) FROM dbo.GuiaArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId AND archivo.Retirado=0 WHERE vinculo.GuiaId=documento.GuiaId) AS Adjuntos,(SELECT MIN(archivo.ArchivoId) FROM dbo.GuiaArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId AND archivo.Retirado=0 WHERE vinculo.GuiaId=documento.GuiaId) AS PrimerArchivoId,
            CASE WHEN EXISTS(SELECT 1 FROM dbo.AspNetUserRoles AS rolOC INNER JOIN dbo.RolPermiso AS permisoOC ON permisoOC.RoleId=rolOC.RoleId
                WHERE rolOC.UserId=@UsuarioId AND permisoOC.CodigoPermiso=N'OC_CLIENTE.CONSULTAR') THEN oc.NumeroOCCliente END AS NumeroOCCliente,
            confirmacion.ConfirmacionId,confirmacion.NumeroConfirmacion,confirmacion.FechaConfirmacion,
            (SELECT COUNT_BIG(1) FROM dbo.ConfirmacionArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId AND archivo.Retirado=0 WHERE vinculo.ConfirmacionId=confirmacion.ConfirmacionId) AS AdjuntosConfirmacion,CONVERT(NVARCHAR(MAX),NULL) AS Facturado
        INTO #Pagina FROM dbo.GuiaConformidad AS documento
        INNER JOIN dbo.Presupuesto AS p ON p.PresupuestoId=documento.PresupuestoId OUTER APPLY (SELECT TOP (1) r.ClienteNombre,r.TiendaNombre,r.CodigoMoneda,r.Total FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=p.PresupuestoId ORDER BY r.NumeroRevision DESC) AS fuente LEFT JOIN dbo.OrdenCompraCliente AS oc ON oc.PresupuestoId=p.PresupuestoId LEFT JOIN dbo.ConfirmacionFacturacion AS confirmacion ON confirmacion.OrdenCompraId=oc.OrdenCompraId AND confirmacion.Vigente=1
        LEFT JOIN dbo.Tienda AS tienda ON tienda.TiendaId=p.TiendaId
        INNER JOIN dbo.AspNetUsers AS creador ON creador.Id=documento.UsuarioRegistro
        LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id=documento.UsuarioActualizacion
        WHERE documento.FechaRegistro>=@Desde AND documento.FechaRegistro<@HastaExclusiva AND (@Estado IS NULL OR documento.Estado=@Estado)
            AND (@ClienteId IS NULL OR p.ClienteId=@ClienteId) AND (@TiendaId IS NULL OR p.TiendaId=@TiendaId)
            AND (@Cliente IS NULL OR fuente.ClienteNombre LIKE N'%'+@Cliente+N'%') AND (@Tienda IS NULL OR fuente.TiendaNombre LIKE N'%'+@Tienda+N'%')
            AND (@Busqueda IS NULL OR CONVERT(NVARCHAR(100),documento.NumeroActa) LIKE @Patron ESCAPE N'~' OR CONVERT(NVARCHAR(100),documento.NumeroActa) LIKE @Patron ESCAPE N'~' OR p.NumeroPresupuesto LIKE @Patron ESCAPE N'~' OR fuente.ClienteNombre LIKE @Patron ESCAPE N'~' OR fuente.TiendaNombre LIKE @Patron ESCAPE N'~')
            AND (@Confirmada IS NULL OR (@Confirmada=1 AND confirmacion.ConfirmacionId IS NOT NULL) OR (@Confirmada=0 AND confirmacion.ConfirmacionId IS NULL));
        SELECT (SELECT pagina.Id,pagina.PadreId,pagina.PresupuestoId,pagina.PresupuestoNumero,pagina.TipoAtencion,pagina.ClienteNombre,pagina.TiendaNombre,pagina.TiendaCentroSAPFICO,pagina.NumeroInterno,pagina.NumeroDocumento,
            pagina.Estado,pagina.FechaDocumento,pagina.CodigoMoneda,pagina.Importe,pagina.FechaRegistro,pagina.UsuarioRegistro,pagina.FechaActualizacion,pagina.UsuarioActualizacion,pagina.VersionFila,pagina.VersionPadre,pagina.Adjuntos,pagina.PrimerArchivoId,
            pagina.NumeroOCCliente,pagina.ConfirmacionId,pagina.NumeroConfirmacion,pagina.FechaConfirmacion,pagina.AdjuntosConfirmacion,JSON_QUERY(pagina.Facturado) AS Facturado
            FROM #Pagina AS pagina ORDER BY pagina.FechaRegistro DESC,pagina.Id DESC OFFSET (CONVERT(BIGINT,@Pagina)-1)*20 ROWS FETCH NEXT 20 ROWS ONLY FOR JSON PATH,INCLUDE_NULL_VALUES) AS Datos;
        SELECT COUNT_BIG(1) AS Total FROM #Pagina AS pagina;
        DROP TABLE #Pagina;
    END TRY
    BEGIN CATCH
        IF OBJECT_ID(N'tempdb..#Pagina') IS NOT NULL DROP TABLE #Pagina;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_SeguimientoEJECUCION_Guardar.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Excluye los presupuestos eliminados.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Guarda Ejecución del trabajo con idempotencia, concurrencia, archivos y auditoría.
-- =============================================
-- Firma: FRANCO LARA | Create date: 07/11/2026 | Distingue entre permisos de registro y edición del documento.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Exige aceptación y mantiene el bloqueo de facturación al registrar la ejecución.
USE [SistemaWebHYT];
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
CREATE OR ALTER PROCEDURE dbo.spu_SeguimientoEJECUCION_Guardar
    @UsuarioId NVARCHAR(128),@CorrelacionId UNIQUEIDENTIFIER,@PadreId BIGINT,@VersionPadre BINARY(8),@Datos NVARCHAR(MAX),
    @Id BIGINT=NULL,@VersionOriginal BINARY(8)=NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT=0;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,CASE WHEN @Id IS NULL THEN N'EJECUCION.CREAR' ELSE N'EJECUCION.MODIFICAR' END) = 0
            THROW 51700,N'[HYT_PERMISO] No tiene permiso para esta acción.',1;
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'EJECUCION.EDITAR')
            THROW 51400,N'[HYT_PERMISO] No tiene permiso para esta operación documental.',1;
        IF @@TRANCOUNT<>0 THROW 51402,N'[HYT_VALIDACION] La operación administra su transacción.',1;
        IF @CorrelacionId IS NULL OR @CorrelacionId='00000000-0000-0000-0000-000000000000' OR @PadreId IS NULL OR @PadreId<=0 OR @Datos IS NULL OR ISJSON(@Datos)<>1 OR LEFT(LTRIM(@Datos),1)<>N'{'
            THROW 51403,N'[HYT_VALIDACION] Datos o identificador de operación no válidos.',1;
        DECLARE @Motivo NVARCHAR(1000)=NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos,N'$.MotivoCambio'))),N'');
        IF @Id IS NOT NULL AND @Motivo IS NULL THROW 51404,N'[HYT_VALIDACION] Indica el motivo de la modificación.',1;
        IF LEN(JSON_VALUE(@Datos,N'$.MotivoCambio'))>1000 THROW 51404,N'[HYT_VALIDACION] El motivo admite hasta 1000 caracteres.',1;
        IF EXISTS (SELECT 1 FROM OPENJSON(@Datos) AS campo WHERE campo.[key]=N'Responsable' AND LEN(campo.value)>150) THROW 51405,N'[HYT_VALIDACION] Texto demasiado largo: Responsable.',1;
        DECLARE @Responsable NVARCHAR(150)=NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos,N'$.Responsable'))),N'');
        IF NULLIF(JSON_VALUE(@Datos,N'$.FechaProgramada'),N'') IS NOT NULL AND TRY_CONVERT(DATE,NULLIF(JSON_VALUE(@Datos,N'$.FechaProgramada'),N'')) IS NULL THROW 51406,N'[HYT_VALIDACION] Formato no válido: FechaProgramada.',1;
        IF LEN(JSON_VALUE(@Datos,N'$.FechaProgramada'))>10 THROW 51406,N'[HYT_VALIDACION] Usa una fecha sin hora: FechaProgramada.',1;
        DECLARE @FechaProgramada DATE=TRY_CONVERT(DATE,NULLIF(JSON_VALUE(@Datos,N'$.FechaProgramada'),N''));
        IF NULLIF(JSON_VALUE(@Datos,N'$.FechaInicioReal'),N'') IS NOT NULL AND TRY_CONVERT(DATE,NULLIF(JSON_VALUE(@Datos,N'$.FechaInicioReal'),N'')) IS NULL THROW 51406,N'[HYT_VALIDACION] Formato no válido: FechaInicioReal.',1;
        IF LEN(JSON_VALUE(@Datos,N'$.FechaInicioReal'))>10 THROW 51406,N'[HYT_VALIDACION] Usa una fecha sin hora: FechaInicioReal.',1;
        DECLARE @FechaInicioReal DATE=TRY_CONVERT(DATE,NULLIF(JSON_VALUE(@Datos,N'$.FechaInicioReal'),N''));
        IF NULLIF(JSON_VALUE(@Datos,N'$.FechaTerminoReal'),N'') IS NOT NULL AND TRY_CONVERT(DATE,NULLIF(JSON_VALUE(@Datos,N'$.FechaTerminoReal'),N'')) IS NULL THROW 51406,N'[HYT_VALIDACION] Formato no válido: FechaTerminoReal.',1;
        IF LEN(JSON_VALUE(@Datos,N'$.FechaTerminoReal'))>10 THROW 51406,N'[HYT_VALIDACION] Usa una fecha sin hora: FechaTerminoReal.',1;
        DECLARE @FechaTerminoReal DATE=TRY_CONVERT(DATE,NULLIF(JSON_VALUE(@Datos,N'$.FechaTerminoReal'),N''));
        IF EXISTS (SELECT 1 FROM OPENJSON(@Datos) AS campo WHERE campo.[key]=N'Descripcion' AND LEN(campo.value)>2000) THROW 51405,N'[HYT_VALIDACION] Texto demasiado largo: Descripcion.',1;
        DECLARE @Descripcion NVARCHAR(2000)=NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos,N'$.Descripcion'))),N'');
        DECLARE @TipoOperacion NVARCHAR(40)=N'EJECUCION_GUARDAR',@Huella CHAR(64)=CONVERT(CHAR(64),HASHBYTES('SHA2_256',CONVERT(VARBINARY(MAX),CONCAT(CONVERT(NVARCHAR(MAX),N'EJECUCION_GUARDAR|'),@PadreId,N'|',COALESCE(@Id,0),N'|',CONVERT(NVARCHAR(16),@VersionOriginal,2),N'|',CONVERT(NVARCHAR(16),@VersionPadre,2),N'|',@Datos))),2);
        BEGIN TRANSACTION;
        SET @Propia=1;
        DECLARE @Resultado BIGINT,@ArchivoId BIGINT,@ActorAnterior NVARCHAR(128),@HuellaAnterior CHAR(64),@TipoAnterior NVARCHAR(40),@PadreAnterior BIGINT;
        SELECT @Resultado=operacion.RegistroId,@ArchivoId=operacion.ArchivoId,@ActorAnterior=operacion.UsuarioId,@HuellaAnterior=operacion.Huella,@TipoAnterior=operacion.TipoOperacion,@PadreAnterior=operacion.PadreId
        FROM dbo.DocumentoOperacion AS operacion WITH (UPDLOCK,HOLDLOCK) WHERE operacion.OperacionId=@CorrelacionId;
        IF @Resultado IS NOT NULL
        BEGIN
            IF @ActorAnterior<>@UsuarioId OR @HuellaAnterior<>@Huella OR @TipoAnterior<>@TipoOperacion OR @PadreAnterior<>@PadreId
                THROW 51409,N'[HYT_VALIDACION] Este identificador de operación ya se usó con otros datos. Vuelve a abrir el formulario.',1;
            COMMIT TRANSACTION;
            SELECT @Resultado AS Id,@ArchivoId AS ArchivoId;
            RETURN;
        END;
        DECLARE @PresupuestoId BIGINT,@TipoAtencion NVARCHAR(20),@EstadoPresupuesto NVARCHAR(20),@FechaEnvio DATE,@Moneda NVARCHAR(3),@Estado NVARCHAR(40)=N'PENDIENTE',@Anterior NVARCHAR(MAX),@Nuevo NVARCHAR(MAX);
        SET @PresupuestoId=@PadreId;
        SELECT @TipoAtencion=p.TipoAtencion FROM dbo.Presupuesto AS p WITH (UPDLOCK,HOLDLOCK) WHERE p.FechaEliminacion IS NULL AND p.PresupuestoId=@PresupuestoId;
        IF @TipoAtencion IS NULL THROW 51410,N'[HYT_VALIDACION] El presupuesto no existe.',1;
        IF NOT EXISTS (SELECT 1 FROM dbo.Presupuesto AS p WHERE p.PresupuestoId=@PadreId AND p.VersionFila=@VersionPadre)
            THROW 51411,N'[HYT_CONCURRENCIA] El presupuesto cambió. Vuelve a consultarlo.',1;
        SELECT TOP (1) @EstadoPresupuesto=r.Estado,@FechaEnvio=r.FechaEnvio FROM dbo.PresupuestoRevision AS r WITH (HOLDLOCK) WHERE r.PresupuestoId=@PresupuestoId ORDER BY r.NumeroRevision DESC;
        IF @EstadoPresupuesto IS NULL OR @EstadoPresupuesto=N'CANCELADO' THROW 51412,N'[HYT_VALIDACION] El presupuesto no admite este registro.',1;
        IF @Id IS NULL AND NOT EXISTS (
            SELECT 1 FROM dbo.fn_Presupuesto_Estado(@PresupuestoId,@EstadoPresupuesto,@FechaEnvio) AS flujo
            WHERE flujo.Estado IN (N'APROBADO',N'LISTA_FACTURAR'))
            THROW 51416,N'[HYT_VALIDACION] Registra la ejecución después de la aceptación y antes de facturar el presupuesto.',1;
        IF EXISTS (SELECT 1 FROM dbo.OrdenCompraCliente AS oc INNER JOIN dbo.ReferenciaComprobanteExterno AS referencia ON referencia.OrdenCompraId=oc.OrdenCompraId AND referencia.Vigente=1 WHERE oc.PresupuestoId=@PresupuestoId)
            THROW 51412,N'[HYT_VALIDACION] Retira primero el marcado facturado antes de modificar documentos del expediente.',1;
        IF @Id IS NOT NULL
        BEGIN
            SELECT @Anterior=(SELECT documento.Responsable, documento.FechaProgramada, documento.FechaInicioReal, documento.FechaTerminoReal, documento.Descripcion, documento.Estado FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES),@Estado=documento.Estado
            FROM dbo.Ejecucion AS documento WITH (UPDLOCK,HOLDLOCK) WHERE documento.EjecucionId=@Id AND documento.PresupuestoId=@PadreId AND documento.VersionFila=@VersionOriginal;
            IF @Anterior IS NULL THROW 51411,N'[HYT_CONCURRENCIA] El registro cambió o no pertenece al expediente. Vuelve a consultarlo.',1;
        END;
        IF @Id IS NULL AND EXISTS (SELECT 1 FROM dbo.Ejecucion AS documento WITH (UPDLOCK,HOLDLOCK) WHERE documento.PresupuestoId=@PadreId) THROW 51413,N'[HYT_VALIDACION] Ya existe este registro. Ábrelo para consultar o modificar.',1;
        IF @FechaTerminoReal IS NOT NULL AND (@FechaInicioReal IS NULL OR @FechaTerminoReal<@FechaInicioReal) THROW 51417,N'[HYT_VALIDACION] Revisa inicio y término reales.',1;
        IF @Estado=N'CANCELADA' THROW 51415,N'[HYT_VALIDACION] Reactiva la ejecución antes de editarla.',1;
        IF @Estado=N'PROGRAMADA' AND @FechaProgramada IS NULL THROW 51417,N'[HYT_VALIDACION] La ejecución programada necesita fecha.',1;
        IF @Estado IN (N'EN_EJECUCION',N'TERMINADA') AND (@FechaInicioReal IS NULL OR @Responsable IS NULL OR (@Estado=N'TERMINADA' AND @FechaTerminoReal IS NULL))
            THROW 51417,N'[HYT_VALIDACION] Conserva responsable y fechas reales según el estado.',1;
        IF @Id IS NULL
        BEGIN
            INSERT INTO dbo.Ejecucion (Responsable,FechaProgramada,FechaInicioReal,FechaTerminoReal,Descripcion,PresupuestoId,UsuarioRegistro) VALUES (@Responsable,@FechaProgramada,@FechaInicioReal,@FechaTerminoReal,@Descripcion,@PadreId,@UsuarioId);
            SET @Id=CONVERT(BIGINT,SCOPE_IDENTITY());
        END
        ELSE UPDATE dbo.Ejecucion SET Responsable=@Responsable,FechaProgramada=@FechaProgramada,FechaInicioReal=@FechaInicioReal,FechaTerminoReal=@FechaTerminoReal,Descripcion=@Descripcion,FechaActualizacion=SYSUTCDATETIME(),UsuarioActualizacion=@UsuarioId WHERE EjecucionId=@Id;
        IF JSON_QUERY(@Datos,N'$.Adjunto') IS NOT NULL THROW 51419,N'[HYT_VALIDACION] Esta ficha no admite adjuntos.',1;
        SELECT @Nuevo=(SELECT actual.Responsable, actual.FechaProgramada, actual.FechaInicioReal, actual.FechaTerminoReal, actual.Descripcion, actual.Estado FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES) FROM dbo.Ejecucion AS actual WHERE actual.EjecucionId=@Id;
        DECLARE @Cambios NVARCHAR(MAX)=(SELECT JSON_QUERY(@Anterior) AS Anterior,JSON_QUERY(@Nuevo) AS Nuevo,@ArchivoId AS ArchivoAgregado,JSON_QUERY(JSON_QUERY(@Datos,N'$.RetirarAdjuntos')) AS ArchivosRetirados FOR JSON PATH,WITHOUT_ARRAY_WRAPPER),
            @Registro NVARCHAR(100)=CONVERT(NVARCHAR(100),@Id),@Accion NVARCHAR(60)=CASE WHEN @Anterior IS NULL THEN N'CREAR' ELSE N'ACTUALIZAR' END;
        DECLARE @EstadoAnterior NVARCHAR(40)=CASE WHEN @Anterior IS NULL THEN NULL ELSE @Estado END;
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@CorrelacionId,N'Ejecucion',@Registro,@Accion,@EstadoAnterior,@Estado,NULL,@Motivo,@Cambios;
        UPDATE dbo.Presupuesto SET FechaActualizacion=SYSUTCDATETIME(),UsuarioActualizacion=@UsuarioId WHERE PresupuestoId=@PresupuestoId;
        INSERT INTO dbo.DocumentoOperacion (OperacionId,TipoOperacion,PadreId,RegistroId,ArchivoId,Huella,UsuarioId)
        VALUES (@CorrelacionId,@TipoOperacion,@PadreId,@Id,@ArchivoId,@Huella,@UsuarioId);
        COMMIT TRANSACTION;
        SELECT @Id AS Id,@ArchivoId AS ArchivoId;
    END TRY
    BEGIN CATCH
        IF @Propia=1 AND XACT_STATE()<>0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_SeguimientoEJECUCION_Obtener.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Excluye los presupuestos eliminados.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Consulta Ejecución del trabajo, contexto, adjuntos e historial paginado.
-- =============================================
-- Firma: FRANCO LARA | Create date: 06/11/2026 | Numeración visible del presupuesto por año/mes de registro en Lima y correlativo mensual.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Devuelve el estado comercial actual para validar el alta de Ejecución.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_SeguimientoEJECUCION_Obtener
    @UsuarioId NVARCHAR(128),@Id BIGINT=NULL,@PadreId BIGINT=NULL,@PaginaAuditoria INT=1
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'EJECUCION.CONSULTAR')
            THROW 51400,N'[HYT_PERMISO] No tiene permiso para esta operación documental.',1;
        IF @PaginaAuditoria<1 OR @PaginaAuditoria>100000000 THROW 51420,N'[HYT_VALIDACION] Página no válida.',1;
        IF @Id IS NULL AND @PadreId IS NULL THROW 51420,N'[HYT_VALIDACION] Selecciona el expediente.',1;
        DECLARE @PadreReal BIGINT;
        IF @Id IS NOT NULL SELECT @PadreReal=documento.PresupuestoId FROM dbo.Ejecucion AS documento WHERE documento.EjecucionId=@Id;
        IF @Id IS NOT NULL AND (@PadreReal IS NULL OR (@PadreId IS NOT NULL AND @PadreId<>@PadreReal)) THROW 51420,N'[HYT_VALIDACION] El registro no pertenece al expediente.',1;
        IF @Id IS NOT NULL SET @PadreId=@PadreReal;
        ELSE SELECT @Id=documento.EjecucionId FROM dbo.Ejecucion AS documento WHERE documento.PresupuestoId=@PadreId;
        DECLARE @PresupuestoId BIGINT;
        SET @PresupuestoId=@PadreId;
        SELECT (SELECT N'EJECUCION' AS Tipo,@PadreId AS PadreId,p.PresupuestoId,p.NumeroPresupuesto AS PresupuestoNumero,p.TipoAtencion,p.ClienteId,p.TiendaId,
            fuente.RevisionId AS RevisionPresupuestoId,fuente.NumeroRevision,fuente.ClienteNombre,fuente.TiendaNombre,flujo.Estado AS EstadoPresupuesto,fuente.CodigoMoneda,fuente.Total AS TotalPresupuesto,
            p.VersionFila AS VersionPadre,oc.OrdenCompraId,oc.NumeroRegistroInterno AS NumeroInternoOC,oc.NumeroOCCliente,oc.Estado AS EstadoOC,
            guia.GuiaId,guia.NumeroActa,guia.Estado AS EstadoGuia,ejecucion.EjecucionId,ejecucion.Estado AS EstadoEjecucion,
            confirmacion.ConfirmacionId,confirmacion.NumeroConfirmacion,confirmacion.FechaConfirmacion,
            JSON_QUERY((SELECT documento.EjecucionId, documento.PresupuestoId, documento.Responsable, documento.FechaProgramada, documento.FechaInicioReal, documento.FechaTerminoReal, documento.Descripcion, documento.Estado, documento.FechaRegistro, documento.FechaActualizacion, documento.VersionFila,creador.Nombres AS UsuarioRegistro,editor.Nombres AS UsuarioActualizacion,documento.Estado AS EstadoDocumento
                FROM dbo.Ejecucion AS documento INNER JOIN dbo.AspNetUsers AS creador ON creador.Id=documento.UsuarioRegistro
                LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id=documento.UsuarioActualizacion WHERE documento.EjecucionId=@Id FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES)) AS Documento,
            JSON_QUERY((SELECT r.RevisionId,r.NumeroRevision,r.FechaEmision,r.CodigoMoneda,r.Total,r.Estado FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=p.PresupuestoId ORDER BY r.NumeroRevision DESC FOR JSON PATH,INCLUDE_NULL_VALUES)) AS Revisiones,
            JSON_QUERY((SELECT anterior.ConfirmacionId,anterior.NumeroConfirmacion,anterior.FechaConfirmacion,anterior.Vigente FROM dbo.ConfirmacionFacturacion AS anterior WHERE anterior.OrdenCompraId=oc.OrdenCompraId ORDER BY anterior.ConfirmacionId DESC FOR JSON PATH,INCLUDE_NULL_VALUES)) AS Confirmaciones,
            JSON_QUERY(N'[]') AS Adjuntos
        FROM dbo.Presupuesto AS p
        OUTER APPLY (SELECT TOP (1) r.RevisionId,r.NumeroRevision,r.ClienteNombre,r.TiendaNombre,r.Estado,r.FechaEnvio,r.CodigoMoneda,r.Total FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=p.PresupuestoId ORDER BY r.NumeroRevision DESC) AS fuente
        CROSS APPLY dbo.fn_Presupuesto_Estado(p.PresupuestoId,fuente.Estado,fuente.FechaEnvio) AS flujo
        LEFT JOIN dbo.OrdenCompraCliente AS oc ON oc.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.GuiaConformidad AS guia ON guia.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.Ejecucion AS ejecucion ON ejecucion.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.ConfirmacionFacturacion AS confirmacion ON confirmacion.OrdenCompraId=oc.OrdenCompraId AND confirmacion.Vigente=1
        WHERE p.FechaEliminacion IS NULL AND p.PresupuestoId=@PresupuestoId FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES) AS Datos;
        SELECT evento.EventoId,evento.Accion,evento.EstadoAnterior,evento.EstadoNuevo,evento.FechaRegistro,evento.FechaEvento,usuario.Nombres AS Usuario,evento.Motivo,evento.CambiosJson
        FROM dbo.EventoAuditoria AS evento INNER JOIN dbo.AspNetUsers AS usuario ON usuario.Id=evento.UsuarioId
        WHERE evento.Entidad=N'Ejecucion' AND evento.RegistroId=CONVERT(NVARCHAR(100),@Id)
        ORDER BY evento.EventoId DESC OFFSET (CONVERT(BIGINT,@PaginaAuditoria)-1)*20 ROWS FETCH NEXT 20 ROWS ONLY;
        SELECT COUNT_BIG(1) AS Total FROM dbo.EventoAuditoria AS evento WHERE evento.Entidad=N'Ejecucion' AND evento.RegistroId=CONVERT(NVARCHAR(100),@Id);
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_SeguimientoEJECUCION_Listar.sql
-- Firma: FRANCO LARA | Create date: 12/12/2026 | Devuelve el FICO junto al nombre de tienda del presupuesto.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Lista Ejecución del trabajo por fecha/búsqueda, adjuntos y confirmación; veinte por página.
-- =============================================
-- Firma: FRANCO LARA | Create date: 05/11/2026 | Filtros cliente y tienda conservados desde dashboard.
-- Firma: FRANCO LARA | Create date: 06/11/2026 | Numeración visible del presupuesto por año/mes de registro en Lima y correlativo mensual.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_SeguimientoEJECUCION_Listar
    @UsuarioId NVARCHAR(128),@Desde DATETIME2(3),@HastaExclusiva DATETIME2(3),@Pagina INT=1,@Busqueda NVARCHAR(200)=NULL,@Estado NVARCHAR(40)=NULL,@Confirmada BIT=NULL,@Cliente NVARCHAR(200)=NULL,@Tienda NVARCHAR(200)=NULL
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'EJECUCION.CONSULTAR')
            THROW 51400,N'[HYT_PERMISO] No tiene permiso para esta operación documental.',1;
        IF @Pagina<1 OR @Pagina>100000000 OR @Desde IS NULL OR @HastaExclusiva IS NULL OR @HastaExclusiva<=@Desde THROW 51420,N'[HYT_VALIDACION] Revisa rango de fechas y página.',1;
        SET @Busqueda=NULLIF(LTRIM(RTRIM(@Busqueda)),N'');
        DECLARE @Patron NVARCHAR(410)=N'%' + REPLACE(REPLACE(REPLACE(REPLACE(@Busqueda,N'~',N'~~'),N'%',N'~%'),N'_',N'~_'),N'[',N'~[') + N'%';
        SELECT documento.EjecucionId AS Id,documento.PresupuestoId AS PadreId,p.PresupuestoId,p.NumeroPresupuesto AS PresupuestoNumero,p.TipoAtencion,fuente.ClienteNombre,fuente.TiendaNombre,tienda.CentroSAPFICO AS TiendaCentroSAPFICO,
            CONVERT(NVARCHAR(100),documento.EjecucionId) AS NumeroInterno,CONVERT(NVARCHAR(100),documento.EjecucionId) AS NumeroDocumento,documento.Estado AS Estado,documento.FechaProgramada AS FechaDocumento,
            fuente.CodigoMoneda,CONVERT(DECIMAL(19,2),NULL) AS Importe,
            documento.FechaRegistro,creador.Nombres AS UsuarioRegistro,documento.FechaActualizacion,editor.Nombres AS UsuarioActualizacion,CONVERT(BINARY(8),documento.VersionFila) AS VersionFila,
            CONVERT(BINARY(8),p.VersionFila) AS VersionPadre,CONVERT(BIGINT,0) AS Adjuntos,CONVERT(BIGINT,NULL) AS PrimerArchivoId,
            confirmacion.ConfirmacionId,confirmacion.NumeroConfirmacion,confirmacion.FechaConfirmacion,
            (SELECT COUNT_BIG(1) FROM dbo.ConfirmacionArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId AND archivo.Retirado=0 WHERE vinculo.ConfirmacionId=confirmacion.ConfirmacionId) AS AdjuntosConfirmacion,CONVERT(NVARCHAR(MAX),NULL) AS Facturado
        INTO #Pagina FROM dbo.Ejecucion AS documento
        INNER JOIN dbo.Presupuesto AS p ON p.PresupuestoId=documento.PresupuestoId OUTER APPLY (SELECT TOP (1) r.ClienteNombre,r.TiendaNombre,r.CodigoMoneda,r.Total FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=p.PresupuestoId ORDER BY r.NumeroRevision DESC) AS fuente LEFT JOIN dbo.OrdenCompraCliente AS oc ON oc.PresupuestoId=p.PresupuestoId LEFT JOIN dbo.ConfirmacionFacturacion AS confirmacion ON confirmacion.OrdenCompraId=oc.OrdenCompraId AND confirmacion.Vigente=1
        LEFT JOIN dbo.Tienda AS tienda ON tienda.TiendaId=p.TiendaId
        INNER JOIN dbo.AspNetUsers AS creador ON creador.Id=documento.UsuarioRegistro
        LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id=documento.UsuarioActualizacion
        WHERE documento.FechaRegistro>=@Desde AND documento.FechaRegistro<@HastaExclusiva AND (@Estado IS NULL OR documento.Estado=@Estado)
            AND (@Cliente IS NULL OR fuente.ClienteNombre LIKE N'%'+@Cliente+N'%') AND (@Tienda IS NULL OR fuente.TiendaNombre LIKE N'%'+@Tienda+N'%')
            AND (@Busqueda IS NULL OR CONVERT(NVARCHAR(100),documento.EjecucionId) LIKE @Patron ESCAPE N'~' OR CONVERT(NVARCHAR(100),documento.EjecucionId) LIKE @Patron ESCAPE N'~' OR p.NumeroPresupuesto LIKE @Patron ESCAPE N'~' OR fuente.ClienteNombre LIKE @Patron ESCAPE N'~' OR fuente.TiendaNombre LIKE @Patron ESCAPE N'~')
            AND (@Confirmada IS NULL OR (@Confirmada=1 AND confirmacion.ConfirmacionId IS NOT NULL) OR (@Confirmada=0 AND confirmacion.ConfirmacionId IS NULL));
        SELECT (SELECT pagina.Id,pagina.PadreId,pagina.PresupuestoId,pagina.PresupuestoNumero,pagina.TipoAtencion,pagina.ClienteNombre,pagina.TiendaNombre,pagina.TiendaCentroSAPFICO,pagina.NumeroInterno,pagina.NumeroDocumento,
            pagina.Estado,pagina.FechaDocumento,pagina.CodigoMoneda,pagina.Importe,pagina.FechaRegistro,pagina.UsuarioRegistro,pagina.FechaActualizacion,pagina.UsuarioActualizacion,pagina.VersionFila,pagina.VersionPadre,pagina.Adjuntos,pagina.PrimerArchivoId,
            pagina.ConfirmacionId,pagina.NumeroConfirmacion,pagina.FechaConfirmacion,pagina.AdjuntosConfirmacion,JSON_QUERY(pagina.Facturado) AS Facturado
            FROM #Pagina AS pagina ORDER BY pagina.FechaRegistro DESC,pagina.Id DESC OFFSET (CONVERT(BIGINT,@Pagina)-1)*20 ROWS FETCH NEXT 20 ROWS ONLY FOR JSON PATH,INCLUDE_NULL_VALUES) AS Datos;
        SELECT COUNT_BIG(1) AS Total FROM #Pagina AS pagina;
        DROP TABLE #Pagina;
    END TRY
    BEGIN CATCH
        IF OBJECT_ID(N'tempdb..#Pagina') IS NOT NULL DROP TABLE #Pagina;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_SeguimientoCONFIRMACION_Listar.sql
-- Firma: FRANCO LARA | Create date: 12/12/2026 | Devuelve el FICO junto al nombre de tienda del presupuesto.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Lista Confirmación del cliente por fecha/búsqueda, adjuntos y confirmación; veinte por página.
-- =============================================
-- Firma: FRANCO LARA | Create date: 05/11/2026 | Filtros cliente y tienda conservados desde dashboard.
-- Firma: FRANCO LARA | Create date: 06/11/2026 | Numeración visible del presupuesto por año/mes de registro en Lima y correlativo mensual.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_SeguimientoCONFIRMACION_Listar
    @UsuarioId NVARCHAR(128),@Desde DATETIME2(3),@HastaExclusiva DATETIME2(3),@Pagina INT=1,@Busqueda NVARCHAR(200)=NULL,@Estado NVARCHAR(40)=NULL,@Confirmada BIT=NULL,@Cliente NVARCHAR(200)=NULL,@Tienda NVARCHAR(200)=NULL
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'CONFIRMACIONES.CONSULTAR')
            THROW 51400,N'[HYT_PERMISO] No tiene permiso para esta operación documental.',1;
        IF @Pagina<1 OR @Pagina>100000000 OR @Desde IS NULL OR @HastaExclusiva IS NULL OR @HastaExclusiva<=@Desde THROW 51420,N'[HYT_VALIDACION] Revisa rango de fechas y página.',1;
        SET @Busqueda=NULLIF(LTRIM(RTRIM(@Busqueda)),N'');
        DECLARE @Patron NVARCHAR(410)=N'%' + REPLACE(REPLACE(REPLACE(REPLACE(@Busqueda,N'~',N'~~'),N'%',N'~%'),N'_',N'~_'),N'[',N'~[') + N'%';
        SELECT documento.ConfirmacionId AS Id,documento.OrdenCompraId AS PadreId,p.PresupuestoId,p.NumeroPresupuesto AS PresupuestoNumero,p.TipoAtencion,fuente.ClienteNombre,fuente.TiendaNombre,tienda.CentroSAPFICO AS TiendaCentroSAPFICO,
            CONVERT(NVARCHAR(100),documento.NumeroConfirmacion) AS NumeroInterno,CONVERT(NVARCHAR(100),documento.NumeroConfirmacion) AS NumeroDocumento,CASE WHEN documento.Vigente=1 THEN N'VIGENTE' ELSE N'RETIRADA' END AS Estado,documento.FechaConfirmacion AS FechaDocumento,
            fuente.CodigoMoneda,CONVERT(DECIMAL(19,2),NULL) AS Importe,
            documento.FechaRegistro,creador.Nombres AS UsuarioRegistro,documento.FechaActualizacion,editor.Nombres AS UsuarioActualizacion,CONVERT(BINARY(8),documento.VersionFila) AS VersionFila,
            CONVERT(BINARY(8),oc.VersionFila) AS VersionPadre,(SELECT COUNT_BIG(1) FROM dbo.ConfirmacionArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId AND archivo.Retirado=0 WHERE vinculo.ConfirmacionId=documento.ConfirmacionId) AS Adjuntos,(SELECT MIN(archivo.ArchivoId) FROM dbo.ConfirmacionArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId AND archivo.Retirado=0 WHERE vinculo.ConfirmacionId=documento.ConfirmacionId) AS PrimerArchivoId,
            confirmacion.ConfirmacionId,confirmacion.NumeroConfirmacion,confirmacion.FechaConfirmacion,
            (SELECT COUNT_BIG(1) FROM dbo.ConfirmacionArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId AND archivo.Retirado=0 WHERE vinculo.ConfirmacionId=confirmacion.ConfirmacionId) AS AdjuntosConfirmacion,CONVERT(NVARCHAR(MAX),NULL) AS Facturado
        INTO #Pagina FROM dbo.ConfirmacionFacturacion AS documento INNER JOIN dbo.OrdenCompraCliente AS oc ON oc.OrdenCompraId=documento.OrdenCompraId
        INNER JOIN dbo.Presupuesto AS p ON p.PresupuestoId=oc.PresupuestoId INNER JOIN dbo.PresupuestoRevision AS fuente ON fuente.RevisionId=oc.RevisionId LEFT JOIN dbo.ConfirmacionFacturacion AS confirmacion ON confirmacion.ConfirmacionId=documento.ConfirmacionId
        LEFT JOIN dbo.Tienda AS tienda ON tienda.TiendaId=p.TiendaId
        INNER JOIN dbo.AspNetUsers AS creador ON creador.Id=documento.UsuarioRegistro
        LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id=documento.UsuarioActualizacion
        WHERE documento.FechaRegistro>=@Desde AND documento.FechaRegistro<@HastaExclusiva AND (@Estado IS NULL OR CASE WHEN documento.Vigente=1 THEN N'VIGENTE' ELSE N'RETIRADA' END=@Estado)
            AND (@Cliente IS NULL OR fuente.ClienteNombre LIKE N'%'+@Cliente+N'%') AND (@Tienda IS NULL OR fuente.TiendaNombre LIKE N'%'+@Tienda+N'%')
            AND (@Busqueda IS NULL OR CONVERT(NVARCHAR(100),documento.NumeroConfirmacion) LIKE @Patron ESCAPE N'~' OR CONVERT(NVARCHAR(100),documento.NumeroConfirmacion) LIKE @Patron ESCAPE N'~' OR p.NumeroPresupuesto LIKE @Patron ESCAPE N'~' OR fuente.ClienteNombre LIKE @Patron ESCAPE N'~' OR fuente.TiendaNombre LIKE @Patron ESCAPE N'~')
            AND (@Confirmada IS NULL OR (@Confirmada=1 AND confirmacion.ConfirmacionId IS NOT NULL) OR (@Confirmada=0 AND confirmacion.ConfirmacionId IS NULL));
        SELECT (SELECT pagina.Id,pagina.PadreId,pagina.PresupuestoId,pagina.PresupuestoNumero,pagina.TipoAtencion,pagina.ClienteNombre,pagina.TiendaNombre,pagina.TiendaCentroSAPFICO,pagina.NumeroInterno,pagina.NumeroDocumento,
            pagina.Estado,pagina.FechaDocumento,pagina.CodigoMoneda,pagina.Importe,pagina.FechaRegistro,pagina.UsuarioRegistro,pagina.FechaActualizacion,pagina.UsuarioActualizacion,pagina.VersionFila,pagina.VersionPadre,pagina.Adjuntos,pagina.PrimerArchivoId,
            pagina.ConfirmacionId,pagina.NumeroConfirmacion,pagina.FechaConfirmacion,pagina.AdjuntosConfirmacion,JSON_QUERY(pagina.Facturado) AS Facturado
            FROM #Pagina AS pagina ORDER BY pagina.FechaRegistro DESC,pagina.Id DESC OFFSET (CONVERT(BIGINT,@Pagina)-1)*20 ROWS FETCH NEXT 20 ROWS ONLY FOR JSON PATH,INCLUDE_NULL_VALUES) AS Datos;
        SELECT COUNT_BIG(1) AS Total FROM #Pagina AS pagina;
        DROP TABLE #Pagina;
    END TRY
    BEGIN CATCH
        IF OBJECT_ID(N'tempdb..#Pagina') IS NOT NULL DROP TABLE #Pagina;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_Reporte_Listar.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Excluye los presupuestos eliminados.
-- Firma: FRANCO LARA | Create date: 12/12/2026 | Devuelve el FICO también en los reportes integrales de presupuestos y OC.
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Filtra por cliente y tienda y permite consultar pendientes de subida en los cuadros de OC y de envío; conserva los cuadros de seguimiento y usa el subtotal sin IGV en el reporte integral de OC.
-- Firma: FRANCO LARA | Create date: 09/12/2026 | Devuelve la fecha de emisión en el reporte Presupuesto y conserva el orden por registro.
-- Firma: FRANCO LARA | Create date: 08/12/2026 | Usa el subtotal sin IGV para el reporte Presupuesto y sus sumas por moneda. Reporta la posicion de OC y el total de la revision de presupuesto vinculada. Incluye la fecha y hora de envio de esa revision.
-- Firma: FRANCO LARA | Create date: 04/12/2026 | Agrega Cuadro de envío con datos de la revisión y contactos activos por cargo y nombre de tienda en Tienda/Centro PEW. Agrega Cuadro de pendientes de OC y Cuadro de pendientes HES con sus filtros y referencias.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Aplica el estado comercial en reportes, filtros y presupuestos ganados. Usa los estados calculados de OC para mostrar, imprimir y filtrar.
-- Firma: FRANCO LARA | Create date: 17/11/2026 | Consulta la referencia vigente como fuente de facturación de la OC.
-- Firma: FRANCO LARA | Create date: 10/11/2026 | Incluye comprobantes de venta vinculados en los indicadores de facturación.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Indicadores y reportes por cohorte de registro, moneda y permisos.
-- =============================================
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/11/2026
-- Description:   Filtros comerciales, seguimiento y resultados vacíos coherentes de reportes.
-- =============================================
-- Firma: FRANCO LARA | Create date: 06/11/2026 | Numeración visible del presupuesto por año/mes de registro en Lima y correlativo mensual. Guía sin flujo de estados. OC con trabajo completado acredita término para indicadores de facturación. Reporte integral Presupuesto/OC con estados, referencias, registro de relaciones, filtros de pendientes y exportación completa.
-- Firma: FRANCO LARA | Create date: 07/11/2026 | Controla la impresión integral por perfil.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_Reporte_Listar
    @UsuarioId NVARCHAR(128),@Reporte NVARCHAR(40),@Desde DATETIME2(3),@HastaExclusiva DATETIME2(3),@Pagina INT=1,
    @Cliente NVARCHAR(200)=NULL,@Tienda NVARCHAR(200)=NULL,@Situacion NVARCHAR(30)=NULL,
    @Estado NVARCHAR(40)=NULL,@TipoAtencion NVARCHAR(20)=NULL,@Busqueda NVARCHAR(200)=NULL,
    @PendienteGuia BIT=0,@PendienteOC BIT=0,@PendienteConfirmacion BIT=0,@PendienteFacturar BIT=0,@Exportar BIT=0,
    @ClienteId BIGINT=NULL,@TiendaId BIGINT=NULL,@PendienteSubida BIT=0
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF @Exportar=1 AND dbo.fn_HYTPermiso(@UsuarioId,N'REPORTES.IMPRIMIR')=0
            THROW 51700,N'[HYT_PERMISO] No tiene permiso para imprimir reportes.',1;
        DECLARE @VerPresupuesto BIT=0,@VerOC BIT=0,@VerGuia BIT=0,@VerConfirmacion BIT=0,@VerFactura BIT=0,@VerEjecucion BIT=0;
        IF NOT EXISTS(SELECT 1 FROM dbo.AspNetUsers AS usuario INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'REPORTES.CONSULTAR')
            THROW 51600,N'[HYT_PERMISO] No tiene permiso para consultar reportes.',1;
        SELECT @VerPresupuesto=MAX(CASE WHEN permiso.CodigoPermiso=N'PRESUPUESTOS.CONSULTAR' THEN 1 ELSE 0 END),
            @VerOC=MAX(CASE WHEN permiso.CodigoPermiso=N'OC_CLIENTE.CONSULTAR' THEN 1 ELSE 0 END),
            @VerGuia=MAX(CASE WHEN permiso.CodigoPermiso=N'GUIAS.CONSULTAR' THEN 1 ELSE 0 END),
            @VerConfirmacion=MAX(CASE WHEN permiso.CodigoPermiso=N'CONFIRMACIONES.CONSULTAR' THEN 1 ELSE 0 END),
            @VerFactura=MAX(CASE WHEN permiso.CodigoPermiso=N'FACTURADO.CONSULTAR' THEN 1 ELSE 0 END),
            @VerEjecucion=MAX(CASE WHEN permiso.CodigoPermiso=N'EJECUCION.CONSULTAR' THEN 1 ELSE 0 END)
        FROM dbo.AspNetUserRoles AS rol INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId WHERE rol.UserId=@UsuarioId;
        DECLARE @Legado NVARCHAR(40)=@Reporte;
        SET @Reporte=CASE WHEN @Reporte=N'GANADOS' THEN N'PRESUPUESTO' WHEN @Reporte IN(N'OC_COMPLETADAS',N'OC_CON_ACTA',N'OC_PENDIENTES_FACTURA') THEN N'OC_CLIENTE' ELSE @Reporte END;
        IF @Reporte IS NULL OR @Reporte NOT IN(N'PRESUPUESTO',N'OC_CLIENTE',N'CUADRO_ENVIO',N'PENDIENTES_OC',N'PENDIENTES_HES',N'SEGUIMIENTO_OC',N'SEGUIMIENTO_PRESUPUESTO') OR @Pagina<1 OR @Pagina>100000000 OR @Desde IS NULL OR @HastaExclusiva IS NULL OR @Desde>=@HastaExclusiva
            THROW 51601,N'[HYT_VALIDACION] Revisa reporte, fechas y página.',1;
        DECLARE @EsCuadro BIT=CASE WHEN @Reporte IN(N'CUADRO_ENVIO',N'PENDIENTES_OC',N'PENDIENTES_HES',N'SEGUIMIENTO_PRESUPUESTO') THEN 1 ELSE 0 END;
        DECLARE @EsPresupuesto BIT=CASE WHEN @Reporte=N'PRESUPUESTO' OR @EsCuadro=1 THEN 1 ELSE 0 END;
        DECLARE @MuestraSubida BIT=CASE WHEN @Reporte IN(N'OC_CLIENTE',N'SEGUIMIENTO_OC',N'CUADRO_ENVIO') THEN 1 ELSE 0 END;
        IF @PendienteSubida=1 AND @VerOC=0
            THROW 51600,N'[HYT_PERMISO] No tiene permiso para consultar las OC pendientes de subida.',1;
        IF @PendienteSubida=1 AND @MuestraSubida=0
            THROW 51601,N'[HYT_VALIDACION] El reporte no admite el filtro de subida.',1;
        IF @Reporte=N'PENDIENTES_OC' SET @PendienteOC=1;
        IF (@EsPresupuesto=1 AND @VerPresupuesto=0) OR (@EsPresupuesto=0 AND @VerOC=0)
            OR (@Reporte=N'PENDIENTES_HES' AND (@VerOC=0 OR @VerConfirmacion=0))
            OR (@PendienteGuia=1 AND @VerGuia=0) OR (@PendienteOC=1 AND @VerOC=0) OR (@PendienteConfirmacion=1 AND @VerConfirmacion=0) OR (@PendienteFacturar=1 AND @VerFactura=0)
            THROW 51600,N'[HYT_PERMISO] No tiene permiso para los documentos del reporte.',1;
        IF @TipoAtencion IS NOT NULL AND @TipoAtencion NOT IN(N'INVITACION',N'EMERGENCIA') THROW 51601,N'[HYT_VALIDACION] Tipo de atención no válido.',1;
        IF @Estado IS NOT NULL AND ((@EsPresupuesto=1 AND @Estado NOT IN(N'BORRADOR',N'ENVIADO',N'APROBADO',N'LISTA_FACTURAR',N'FACTURADA',N'CANCELADO')) OR (@EsPresupuesto=0 AND @Estado NOT IN(N'REGISTRADA',N'EJECUTADO',N'CONFIRMADO',N'FACTURADO',N'CANCELADA'))) THROW 51601,N'[HYT_VALIDACION] Estado no válido para el reporte.',1;
        IF @EsPresupuesto=1 AND @Situacion IS NOT NULL THROW 51601,N'[HYT_VALIDACION] El seguimiento corresponde a OC.',1;
        IF @Situacion IS NOT NULL AND @Situacion NOT IN(N'SIN_CONFIRMAR',N'CONFIRMADAS',N'LISTAS',N'FACTURADAS') THROW 51601,N'[HYT_VALIDACION] Situación no válida.',1;
        SET @Busqueda=NULLIF(LTRIM(RTRIM(@Busqueda)),N'');
        DECLARE @Patron NVARCHAR(410)=N'%'+REPLACE(REPLACE(REPLACE(REPLACE(@Busqueda,N'~',N'~~'),N'%',N'~%'),N'_',N'~_'),N'[',N'~[')+N'%';
        SELECT CASE WHEN @EsPresupuesto=1 THEN p.PresupuestoId ELSE oc.OrdenCompraId END AS Id,
            CASE WHEN @EsPresupuesto=1 THEN p.NumeroPresupuesto ELSE CONVERT(NVARCHAR(100),oc.NumeroRegistroInterno) END AS Numero,
            p.NumeroPresupuesto AS PresupuestoNumero,p.FechaRegistro AS PresupuestoRegistro,p.TipoAtencion,
            CASE WHEN @Reporte=N'SEGUIMIENTO_OC' THEN fuente.ClienteNombre ELSE actual.ClienteNombre END AS ClienteNombre,
            CASE WHEN @Reporte=N'SEGUIMIENTO_OC' THEN fuente.TiendaNombre ELSE actual.TiendaNombre END AS TiendaNombre,flujo.Estado AS EstadoPresupuesto,
            CASE WHEN @Reporte=N'SEGUIMIENTO_OC' THEN oc.Cantidad END AS CantidadOC,
            CASE WHEN @Reporte=N'SEGUIMIENTO_OC' THEN oc.Observacion END AS DescripcionOC,
            CASE WHEN @MuestraSubida=1 AND @VerOC=1 THEN oc.FechaSubidaPlataforma END AS FechaSubidaPlataforma,
            subida.PendienteSubida,
            CASE WHEN @Reporte=N'SEGUIMIENTO_OC' THEN oc.FechaRecepcionOC END AS FechaLlegadaOC,
            CASE WHEN @Reporte=N'SEGUIMIENTO_PRESUPUESTO' THEN COALESCE(NULLIF(TRIM(actual.Coordinador),N''),contacto.Coordinador)
                WHEN @EsCuadro=1 THEN contacto.Coordinador END AS Coordinador,
            CASE WHEN @Reporte IN(N'CUADRO_ENVIO',N'PENDIENTES_HES') THEN contacto.Encargado END AS Encargado,
            CASE WHEN @Reporte IN(N'PRESUPUESTO',N'CUADRO_ENVIO',N'PENDIENTES_HES',N'SEGUIMIENTO_PRESUPUESTO') THEN actual.FechaEmision END AS FechaEmision,
            tienda.CentroSAPFICO AS Fico,
            CASE WHEN @Reporte=N'CUADRO_ENVIO' THEN COALESCE(NULLIF(actual.TiendaNombre,N''),tienda.Nombre) END AS CentroPew,
            CASE WHEN @Reporte=N'SEGUIMIENTO_OC'
                THEN COALESCE(CASE WHEN @VerEjecucion=1 THEN CONVERT(DATE,DATEADD(HOUR,-5,COALESCE(ejecucion.FechaTerminoReal,ejecucion.FechaInicioReal))) END,fuente.FechaEjecucion)
                WHEN @Reporte=N'SEGUIMIENTO_PRESUPUESTO'
                THEN COALESCE(CASE WHEN @VerEjecucion=1 THEN CONVERT(DATE,DATEADD(HOUR,-5,COALESCE(ejecucion.FechaTerminoReal,ejecucion.FechaInicioReal))) END,actual.FechaEjecucion)
                WHEN @EsCuadro=1 THEN actual.FechaEjecucion END AS FechaEjecucion,
            CASE WHEN @Reporte=N'PENDIENTES_HES' AND oc.OrdenCompraId IS NOT NULL
                THEN CONVERT(BIT,CASE WHEN flujoOC.Estado=N'EJECUTADO' THEN 1 ELSE 0 END) END AS Realizado,
            CASE WHEN @Reporte=N'PENDIENTES_HES' AND (flujo.Estado=N'CANCELADO' OR oc.Estado=N'CANCELADA')
                THEN CONVERT(BIT,1) ELSE CONVERT(BIT,0) END AS AnularHes,
            CASE WHEN @EsCuadro=1 THEN COALESCE(NULLIF(actual.DescripcionTrabajo,N''),p.Descripcion) END AS DescripcionTrabajo,
            CASE WHEN @EsPresupuesto=1 THEN flujo.Estado ELSE flujoOC.Estado END AS Estado,
            CASE WHEN @EsPresupuesto=1 THEN p.FechaRegistro ELSE oc.FechaRegistro END AS FechaRegistro,
            CASE WHEN @EsPresupuesto=1 THEN actual.CodigoMoneda ELSE fuente.CodigoMoneda END AS CodigoMoneda,
            CASE WHEN @EsPresupuesto=1 THEN actual.Subtotal WHEN @Reporte=N'SEGUIMIENTO_OC' OR @Legado=N'OC_CLIENTE' THEN fuente.Subtotal ELSE fuente.Total END AS Total,
            CASE WHEN @Reporte=N'OC_CLIENTE' AND @VerPresupuesto=1 THEN fuente.FechaEnvio END AS FechaEnvioPresupuesto,
            CASE WHEN @Reporte=N'OC_CLIENTE' AND @VerPresupuesto=1 THEN fuente.HoraEnvio END AS HoraEnvioPresupuesto,
            CASE WHEN @VerOC=1 THEN oc.NumeroRegistroInterno END AS OCInterno,CASE WHEN @VerOC=1 THEN oc.NumeroOCCliente END AS NumeroCliente,CASE WHEN @VerOC=1 THEN oc.Posicion END AS PosicionOC,CASE WHEN @VerOC=1 THEN oc.FechaRegistro END AS OCRegistro,
            CASE WHEN @VerOC=1 AND oc.OrdenCompraId IS NOT NULL THEN flujoOC.Estado END AS EstadoOC,
            CASE WHEN @VerGuia=1 THEN guia.NumeroActa END AS Guia,CASE WHEN @VerGuia=1 AND guia.GuiaId IS NOT NULL THEN N'Guía' END AS TipoGuia,
            CASE WHEN @VerGuia=1 THEN guia.FechaRegistro END AS GuiaRegistro,CASE WHEN @VerGuia=1 THEN guia.FechaActa END AS GuiaFecha,
            CASE WHEN @VerEjecucion=1 THEN ejecucion.EjecucionId END AS EjecucionId,CASE WHEN @VerEjecucion=1 THEN ejecucion.FechaRegistro END AS EjecucionRegistro,
            CASE WHEN @VerEjecucion=1 THEN ejecucion.FechaInicioReal END AS EjecucionInicio,CASE WHEN @VerEjecucion=1 THEN ejecucion.FechaTerminoReal END AS EjecucionTermino,
            CASE WHEN @VerConfirmacion=1 THEN confirmacion.NumeroConfirmacion END AS Confirmacion,CASE WHEN @VerConfirmacion=1 THEN confirmacion.FechaRegistro END AS ConfirmacionRegistro,
            CASE WHEN @VerConfirmacion=1 THEN confirmacion.FechaConfirmacion END AS ConfirmacionFecha,
            CASE WHEN @VerFactura=1 THEN referencia.CodigoTipoDocumento END AS TipoComprobante,CASE WHEN @VerFactura=1 THEN referencia.Serie END AS Serie,
            CASE WHEN @VerFactura=1 THEN referencia.NumeroDocumento END AS NumeroComprobante,CASE WHEN @VerFactura=1 THEN referencia.FechaRegistro END AS FacturadoRegistro,
            CASE WHEN @VerFactura=1 THEN referencia.FechaDocumento END AS ComprobanteFecha,
            CONVERT(BIT,CASE WHEN @VerFactura=1 AND referencia.ReferenciaId IS NOT NULL THEN 1 ELSE 0 END) AS Facturado,
            CASE WHEN referencia.ReferenciaId IS NOT NULL THEN N'FACTURADA' WHEN confirmacion.ConfirmacionId IS NULL THEN N'SIN CONFIRMAR'
                 WHEN oc.Estado NOT IN(N'TRABAJO_COMPLETADO',N'CERRADA_OPERATIVAMENTE') AND (ejecucion.Estado IS NULL OR ejecucion.Estado<>N'TERMINADA') THEN N'TRABAJO PENDIENTE'
                 WHEN guia.GuiaId IS NULL THEN N'GUÍA PENDIENTE' ELSE N'LISTA PARA MARCAR' END AS Situacion
        INTO #Reporte
        FROM dbo.Presupuesto AS p
        CROSS APPLY(SELECT TOP(1) r.RevisionId,r.ClienteNombre,r.TiendaNombre,r.Estado,r.FechaEnvio,r.CodigoMoneda,r.Total,r.Subtotal,r.FechaEmision,r.FechaEjecucion,r.DescripcionTrabajo,r.Coordinador FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=p.PresupuestoId ORDER BY r.NumeroRevision DESC) AS actual
        INNER JOIN dbo.Tienda AS tienda ON tienda.TiendaId=p.TiendaId
        OUTER APPLY (
            SELECT STRING_AGG(CASE WHEN c.Cargo=N'COORDINADOR' THEN CONVERT(NVARCHAR(MAX),c.Nombre) END,N' / ')
                       WITHIN GROUP (ORDER BY c.ContactoId) AS Coordinador,
                   STRING_AGG(CASE WHEN c.Cargo=N'ENCARGADO' THEN CONVERT(NVARCHAR(MAX),c.Nombre) END,N' / ')
                       WITHIN GROUP (ORDER BY c.ContactoId) AS Encargado
            FROM dbo.ContactoCliente AS c
            WHERE @EsCuadro=1 AND c.ClienteId=p.ClienteId AND c.TiendaId=p.TiendaId
                AND c.Activo=1 AND c.Cargo IN (N'COORDINADOR',N'ENCARGADO')
        ) AS contacto
        CROSS APPLY dbo.fn_Presupuesto_Estado(p.PresupuestoId,actual.Estado,actual.FechaEnvio) AS flujo
        LEFT JOIN dbo.OrdenCompraCliente AS oc ON oc.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.PresupuestoRevision AS fuente ON fuente.RevisionId=oc.RevisionId
        LEFT JOIN dbo.GuiaConformidad AS guia ON guia.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.Ejecucion AS ejecucion ON ejecucion.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.ConfirmacionFacturacion AS confirmacion ON confirmacion.OrdenCompraId=oc.OrdenCompraId AND confirmacion.Vigente=1
        OUTER APPLY (
            SELECT r.ReferenciaId,r.CodigoTipoDocumento,r.Serie,r.NumeroDocumento,r.FechaDocumento,r.FechaRegistro
            FROM dbo.ReferenciaComprobanteExterno AS r
            WHERE r.OrdenCompraId=oc.OrdenCompraId AND r.Vigente=1
        ) AS referencia
        CROSS APPLY dbo.fn_OrdenCompraCliente_Estado(oc.Estado,ejecucion.Estado,ejecucion.FechaTerminoReal,confirmacion.ConfirmacionId,referencia.ReferenciaId) AS flujoOC
        CROSS APPLY (VALUES(CONVERT(BIT,CASE
            WHEN @MuestraSubida=1 AND @VerOC=1 AND oc.OrdenCompraId IS NOT NULL
                AND flujoOC.Estado=N'EJECUTADO' AND guia.Estado<>N'ANULADA' AND oc.FechaSubidaPlataforma IS NULL
            THEN 1 ELSE 0 END))) AS subida(PendienteSubida)
        WHERE p.FechaEliminacion IS NULL AND ((@Reporte IN(N'CUADRO_ENVIO',N'PENDIENTES_HES',N'SEGUIMIENTO_PRESUPUESTO') AND actual.FechaEmision>=CONVERT(DATE,DATEADD(HOUR,-5,@Desde))
                    AND actual.FechaEmision<CONVERT(DATE,DATEADD(HOUR,-5,@HastaExclusiva))) OR
               (@Reporte=N'PENDIENTES_OC' AND actual.FechaEjecucion>=CONVERT(DATE,DATEADD(HOUR,-5,@Desde))
                    AND actual.FechaEjecucion<CONVERT(DATE,DATEADD(HOUR,-5,@HastaExclusiva))) OR
               (@Reporte=N'PRESUPUESTO' AND p.FechaRegistro>=@Desde AND p.FechaRegistro<@HastaExclusiva) OR (@EsPresupuesto=0 AND oc.FechaRegistro>=@Desde AND oc.FechaRegistro<@HastaExclusiva))
            AND (@Reporte<>N'PENDIENTES_HES' OR confirmacion.ConfirmacionId IS NULL)
            AND (@Estado IS NULL OR (@EsPresupuesto=1 AND flujo.Estado=@Estado) OR (@EsPresupuesto=0 AND flujoOC.Estado=@Estado))
            AND (@TipoAtencion IS NULL OR p.TipoAtencion=@TipoAtencion)
            AND (@ClienteId IS NULL OR p.ClienteId=@ClienteId) AND (@TiendaId IS NULL OR p.TiendaId=@TiendaId)
            AND (@Cliente IS NULL OR actual.ClienteNombre LIKE N'%'+@Cliente+N'%') AND (@Tienda IS NULL OR actual.TiendaNombre LIKE N'%'+@Tienda+N'%')
            AND (@Busqueda IS NULL OR p.NumeroPresupuesto LIKE @Patron ESCAPE N'~' OR actual.ClienteNombre LIKE @Patron ESCAPE N'~' OR actual.TiendaNombre LIKE @Patron ESCAPE N'~' OR (@VerOC=1 AND oc.NumeroOCCliente LIKE @Patron ESCAPE N'~') OR (@Reporte=N'SEGUIMIENTO_PRESUPUESTO' AND (tienda.CentroSAPFICO LIKE @Patron ESCAPE N'~' OR actual.DescripcionTrabajo LIKE @Patron ESCAPE N'~' OR p.Descripcion LIKE @Patron ESCAPE N'~')) OR (@Reporte=N'SEGUIMIENTO_OC' AND (oc.Posicion LIKE @Patron ESCAPE N'~' OR oc.Observacion LIKE @Patron ESCAPE N'~' OR tienda.CentroSAPFICO LIKE @Patron ESCAPE N'~')) OR (@VerGuia=1 AND guia.NumeroActa LIKE @Patron ESCAPE N'~') OR (@VerConfirmacion=1 AND confirmacion.NumeroConfirmacion LIKE @Patron ESCAPE N'~'))
            AND (@PendienteSubida=0 OR subida.PendienteSubida=1)
            AND (@PendienteGuia=0 OR guia.GuiaId IS NULL) AND (@PendienteOC=0 OR oc.OrdenCompraId IS NULL)
            AND (@PendienteConfirmacion=0 OR (confirmacion.ConfirmacionId IS NULL AND oc.Estado<>N'CANCELADA')) AND (@PendienteFacturar=0 OR (referencia.ReferenciaId IS NULL AND oc.Estado<>N'CANCELADA'))
            AND (@Legado<>N'GANADOS' OR flujo.Estado IN (N'APROBADO',N'LISTA_FACTURAR',N'FACTURADA'))
            AND (@Legado<>N'OC_COMPLETADAS' OR (oc.Estado<>N'CANCELADA' AND (oc.Estado IN(N'TRABAJO_COMPLETADO',N'CERRADA_OPERATIVAMENTE') OR ejecucion.Estado=N'TERMINADA')))
            AND (@Legado<>N'OC_CON_ACTA' OR (oc.Estado<>N'CANCELADA' AND guia.GuiaId IS NOT NULL))
            AND (@Legado<>N'OC_PENDIENTES_FACTURA' OR (oc.Estado<>N'CANCELADA' AND referencia.ReferenciaId IS NULL));
        DELETE reporte FROM #Reporte AS reporte WHERE @Situacion IS NOT NULL AND NOT
            ((@Situacion=N'SIN_CONFIRMAR' AND reporte.Situacion=N'SIN CONFIRMAR') OR (@Situacion=N'CONFIRMADAS' AND reporte.Situacion IN(N'TRABAJO PENDIENTE',N'GUÍA PENDIENTE',N'LISTA PARA MARCAR')) OR (@Situacion=N'LISTAS' AND reporte.Situacion=N'LISTA PARA MARCAR') OR (@Situacion=N'FACTURADAS' AND reporte.Situacion=N'FACTURADA'));
        SELECT COALESCE((SELECT reporte.Id,reporte.Numero,reporte.PresupuestoNumero,reporte.PresupuestoRegistro,reporte.TipoAtencion,reporte.Coordinador,reporte.Encargado,reporte.FechaEmision,reporte.Fico,reporte.CentroPew,reporte.FechaEjecucion,reporte.Realizado,reporte.AnularHes,reporte.DescripcionTrabajo,reporte.ClienteNombre,reporte.TiendaNombre,reporte.EstadoPresupuesto,reporte.Estado,reporte.FechaRegistro,reporte.CodigoMoneda,reporte.Total,
            reporte.CantidadOC,reporte.DescripcionOC,reporte.FechaSubidaPlataforma,reporte.PendienteSubida,reporte.FechaLlegadaOC,reporte.FechaEnvioPresupuesto,reporte.HoraEnvioPresupuesto,reporte.OCInterno,reporte.NumeroCliente,reporte.PosicionOC,reporte.OCRegistro,reporte.EstadoOC,reporte.Guia,reporte.TipoGuia,reporte.GuiaRegistro,reporte.GuiaFecha,
            reporte.EjecucionId,reporte.EjecucionRegistro,reporte.EjecucionInicio,reporte.EjecucionTermino,reporte.Confirmacion,reporte.ConfirmacionRegistro,reporte.ConfirmacionFecha,
            reporte.TipoComprobante,reporte.Serie,reporte.NumeroComprobante,reporte.FacturadoRegistro,reporte.ComprobanteFecha,reporte.Facturado,
            CASE WHEN @VerFactura=1 AND @VerConfirmacion=1 THEN reporte.Situacion END AS Situacion
        FROM #Reporte AS reporte ORDER BY CASE WHEN @Reporte=N'PENDIENTES_OC' THEN reporte.FechaEjecucion WHEN @Reporte IN(N'CUADRO_ENVIO',N'PENDIENTES_HES',N'SEGUIMIENTO_PRESUPUESTO') THEN reporte.FechaEmision END DESC,reporte.FechaRegistro DESC,reporte.Id DESC OFFSET (CASE WHEN @Exportar=1 THEN 0 ELSE (CONVERT(BIGINT,@Pagina)-1)*20 END) ROWS FETCH NEXT (CASE WHEN @Exportar=1 THEN 2147483647 ELSE 20 END) ROWS ONLY FOR JSON PATH,INCLUDE_NULL_VALUES),N'[]') AS Filas;
        SELECT COUNT_BIG(1) AS Total FROM #Reporte;
        SELECT reporte.CodigoMoneda,SUM(reporte.Total) AS Importe,COUNT_BIG(1) AS Cantidad FROM #Reporte AS reporte GROUP BY reporte.CodigoMoneda ORDER BY reporte.CodigoMoneda;
        DROP TABLE #Reporte;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_Dashboard_Obtener.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Excluye los presupuestos eliminados.
-- Firma: FRANCO LARA | Create date: 12/12/2026 | Incluye el FICO de la tienda en las filas de expedientes pendientes.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Cuenta los estados comerciales y la cobertura de los presupuestos ganados. Presenta el avance de OC con las mismas fuentes del listado.
-- Firma: FRANCO LARA | Create date: 17/11/2026 | Consulta la referencia vigente como fuente de facturación de la OC.
-- Firma: FRANCO LARA | Create date: 10/11/2026 | Incluye comprobantes de venta vinculados en los indicadores de facturación. Consolida los eventos de facturación por OC sin duplicados.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Indicadores y reportes por cohorte de registro, moneda y permisos.
-- =============================================
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/11/2026
-- Description:   Filtros comerciales, primeros eventos, resultados vacíos y pendientes históricos paginados.
-- =============================================
-- Firma: FRANCO LARA | Create date: 06/11/2026 | Numeración visible del presupuesto por año/mes de registro en Lima y correlativo mensual. Guía sin flujo de estados. OC con trabajo completado acredita término para indicadores de facturación. Panel operativo por estados actuales y pendientes de OC, guía, confirmación y facturación. Curvas de Confirmación del cliente y Facturado por registro vigente; elimina cálculo de primeros eventos históricos.
-- Firma: FRANCO LARA | Create date: 11/11/2026 | Resume la cobertura de guías y OC vigentes en presupuestos aceptados según permisos.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_Dashboard_Obtener
    @UsuarioId NVARCHAR(128),@Desde DATETIME2(3),@HastaExclusiva DATETIME2(3),@Cliente NVARCHAR(200)=NULL,@Tienda NVARCHAR(200)=NULL,@PaginaPendientes INT=1
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF NOT EXISTS(SELECT 1 FROM dbo.AspNetUsers AS usuario INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'REPORTES.CONSULTAR')
            THROW 51600,N'[HYT_PERMISO] No tiene permiso para consultar indicadores o reportes.',1;
        IF @Desde IS NULL OR @HastaExclusiva IS NULL OR @HastaExclusiva<=@Desde THROW 51601,N'[HYT_VALIDACION] Revisa el rango de fechas.',1;
        DECLARE @VerPresupuesto BIT=0,@VerOC BIT=0,@VerGuia BIT=0;
        SELECT @VerPresupuesto=MAX(CASE WHEN permiso.CodigoPermiso=N'PRESUPUESTOS.CONSULTAR' THEN 1 ELSE 0 END),@VerOC=MAX(CASE WHEN permiso.CodigoPermiso=N'OC_CLIENTE.CONSULTAR' THEN 1 ELSE 0 END),
            @VerGuia=MAX(CASE WHEN permiso.CodigoPermiso=N'GUIAS.CONSULTAR' THEN 1 ELSE 0 END)
        FROM dbo.AspNetUserRoles AS rol INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId WHERE rol.UserId=@UsuarioId;
        SELECT p.PresupuestoId,p.NumeroPresupuesto AS NumeroInterno,p.FechaRegistro,p.TipoAtencion,revision.RevisionId,revision.NumeroRevision,revision.ClienteNombre,revision.TiendaNombre,flujo.Estado,revision.CodigoMoneda,revision.Total
        INTO #Presupuestos FROM dbo.Presupuesto AS p CROSS APPLY(SELECT TOP(1) r.RevisionId,r.NumeroRevision,r.ClienteNombre,r.TiendaNombre,r.Estado,r.FechaEnvio,r.CodigoMoneda,r.Total FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=p.PresupuestoId ORDER BY r.NumeroRevision DESC) AS revision
        CROSS APPLY dbo.fn_Presupuesto_Estado(p.PresupuestoId,revision.Estado,revision.FechaEnvio) AS flujo
        WHERE p.FechaEliminacion IS NULL AND @VerPresupuesto=1 AND p.FechaRegistro>=@Desde AND p.FechaRegistro<@HastaExclusiva AND (@Cliente IS NULL OR revision.ClienteNombre LIKE N'%'+@Cliente+N'%') AND (@Tienda IS NULL OR revision.TiendaNombre LIKE N'%'+@Tienda+N'%');
        SELECT oc.OrdenCompraId,oc.PresupuestoId,oc.NumeroRegistroInterno,oc.NumeroOCCliente,oc.FechaRegistro,oc.Estado,flujoOC.Estado AS EstadoComercial,revision.CodigoMoneda,revision.Total,revision.ClienteNombre,revision.TiendaNombre,p.NumeroPresupuesto AS PresupuestoNumero,
            guia.GuiaId,guia.NumeroActa,guia.Estado AS EstadoGuia,ejecucion.Estado AS EstadoEjecucion,confirmacion.ConfirmacionId,referencia.ReferenciaId
        INTO #Ordenes FROM dbo.OrdenCompraCliente AS oc INNER JOIN dbo.Presupuesto AS p ON p.PresupuestoId=oc.PresupuestoId INNER JOIN dbo.PresupuestoRevision AS revision ON revision.RevisionId=oc.RevisionId
        LEFT JOIN dbo.GuiaConformidad AS guia ON guia.PresupuestoId=oc.PresupuestoId
        LEFT JOIN dbo.Ejecucion AS ejecucion ON ejecucion.PresupuestoId=oc.PresupuestoId
        LEFT JOIN dbo.ConfirmacionFacturacion AS confirmacion ON confirmacion.OrdenCompraId=oc.OrdenCompraId AND confirmacion.Vigente=1
        OUTER APPLY (
            SELECT r.ReferenciaId,r.CodigoTipoDocumento,r.Serie,r.NumeroDocumento,r.FechaDocumento,r.FechaRegistro
            FROM dbo.ReferenciaComprobanteExterno AS r
            WHERE r.OrdenCompraId=oc.OrdenCompraId AND r.Vigente=1
        ) AS referencia
        CROSS APPLY dbo.fn_OrdenCompraCliente_Estado(oc.Estado,ejecucion.Estado,ejecucion.FechaTerminoReal,confirmacion.ConfirmacionId,referencia.ReferenciaId) AS flujoOC
        WHERE @VerOC=1 AND oc.FechaRegistro>=@Desde AND oc.FechaRegistro<@HastaExclusiva AND (@Cliente IS NULL OR revision.ClienteNombre LIKE N'%'+@Cliente+N'%') AND (@Tienda IS NULL OR revision.TiendaNombre LIKE N'%'+@Tienda+N'%');
        IF @PaginaPendientes<1 OR @PaginaPendientes>100000000 THROW 51601,N'[HYT_VALIDACION] Página no válida.',1;
        DECLARE @VerPendientes BIT=0;
        IF @VerPresupuesto=1 AND @VerOC=1 AND @VerGuia=1 SET @VerPendientes=1;
        SELECT p.PresupuestoId AS Id,p.NumeroPresupuesto AS Numero,p.FechaRegistro,p.TipoAtencion,revision.ClienteNombre,revision.TiendaNombre,tienda.CentroSAPFICO AS TiendaCentroSAPFICO,
            CONVERT(BIT,CASE WHEN oc.OrdenCompraId IS NULL THEN 1 ELSE 0 END) AS SinOC,CONVERT(BIT,CASE WHEN guia.GuiaId IS NULL THEN 1 ELSE 0 END) AS SinGuia,
            CONVERT(BIT,CASE WHEN p.TipoAtencion=N'EMERGENCIA' AND flujo.Estado IN (N'BORRADOR',N'ENVIADO') THEN 1 ELSE 0 END) AS EmergenciaPorRegularizar,
            DATEDIFF(DAY,CONVERT(DATE,DATEADD(HOUR,-5,p.FechaRegistro)),CONVERT(DATE,DATEADD(HOUR,-5,SYSUTCDATETIME()))) AS DiasPendiente
        INTO #Pendientes FROM dbo.Presupuesto AS p
        CROSS APPLY(SELECT TOP(1) r.ClienteNombre,r.TiendaNombre,r.Estado,r.FechaEnvio FROM dbo.PresupuestoRevision AS r WHERE r.PresupuestoId=p.PresupuestoId ORDER BY r.NumeroRevision DESC) AS revision
        CROSS APPLY dbo.fn_Presupuesto_Estado(p.PresupuestoId,revision.Estado,revision.FechaEnvio) AS flujo
        LEFT JOIN dbo.Tienda AS tienda ON tienda.TiendaId=p.TiendaId
        LEFT JOIN dbo.OrdenCompraCliente AS oc ON oc.PresupuestoId=p.PresupuestoId AND oc.Estado<>N'CANCELADA'
        LEFT JOIN dbo.GuiaConformidad AS guia ON guia.PresupuestoId=p.PresupuestoId
        WHERE p.FechaEliminacion IS NULL AND @VerPendientes=1 AND flujo.Estado<>N'CANCELADO' AND p.FechaRegistro<@HastaExclusiva
            AND (@Cliente IS NULL OR revision.ClienteNombre LIKE N'%'+@Cliente+N'%') AND (@Tienda IS NULL OR revision.TiendaNombre LIKE N'%'+@Tienda+N'%')
            AND (oc.OrdenCompraId IS NULL OR guia.GuiaId IS NULL OR (p.TipoAtencion=N'EMERGENCIA' AND flujo.Estado IN (N'BORRADOR',N'ENVIADO')));
        SELECT evento.FechaRegistro,evento.Tipo INTO #Eventos
        FROM (SELECT confirmacion.OrdenCompraId,confirmacion.FechaRegistro,N'CONFIRMACION' AS Tipo FROM dbo.ConfirmacionFacturacion AS confirmacion WHERE confirmacion.Vigente=1
            UNION ALL SELECT r.OrdenCompraId,r.FechaRegistro,N'FACTURADO'
            FROM dbo.ReferenciaComprobanteExterno AS r WHERE r.Vigente=1) AS evento
        INNER JOIN dbo.OrdenCompraCliente AS oc ON oc.OrdenCompraId=evento.OrdenCompraId
        INNER JOIN dbo.PresupuestoRevision AS revision ON revision.RevisionId=oc.RevisionId
        WHERE @VerOC=1 AND oc.Estado<>N'CANCELADA' AND evento.FechaRegistro>=@Desde AND evento.FechaRegistro<@HastaExclusiva
            AND (@Cliente IS NULL OR revision.ClienteNombre LIKE N'%'+@Cliente+N'%') AND (@Tienda IS NULL OR revision.TiendaNombre LIKE N'%'+@Tienda+N'%');
        SELECT (SELECT @VerPresupuesto AS VerPresupuestos,@VerOC AS VerOC,@VerPendientes AS VerPendientes,SYSUTCDATETIME() AS ActualizadoUTC,@Desde AS DesdeUTC,@HastaExclusiva AS HastaExclusivaUTC,
            (SELECT COUNT_BIG(1) FROM #Pendientes) AS TotalPendientes,
            (SELECT COUNT_BIG(1) FROM #Pendientes AS pendiente WHERE pendiente.FechaRegistro>=@Desde) AS PendientesPeriodo,
            JSON_QUERY(COALESCE((SELECT pendiente.Id,pendiente.Numero,pendiente.FechaRegistro,pendiente.TipoAtencion,pendiente.ClienteNombre,pendiente.TiendaNombre,pendiente.TiendaCentroSAPFICO,pendiente.SinOC,pendiente.SinGuia,pendiente.EmergenciaPorRegularizar,pendiente.DiasPendiente FROM #Pendientes AS pendiente ORDER BY pendiente.FechaRegistro,pendiente.Id OFFSET (CONVERT(BIGINT,@PaginaPendientes)-1)*20 ROWS FETCH NEXT 20 ROWS ONLY FOR JSON PATH),N'[]')) AS Pendientes,
            JSON_QUERY(COALESCE((SELECT presupuesto.Estado,COUNT_BIG(1) AS Cantidad FROM #Presupuestos AS presupuesto GROUP BY presupuesto.Estado FOR JSON PATH),N'[]')) AS EstadosPresupuesto,
            JSON_QUERY(COALESCE((SELECT orden.EstadoComercial AS Estado,COUNT_BIG(1) AS Cantidad FROM #Ordenes AS orden GROUP BY orden.EstadoComercial FOR JSON PATH),N'[]')) AS EstadosOC,
            (SELECT COUNT_BIG(1) FROM #Presupuestos) AS Presupuestos,
            (SELECT COUNT_BIG(1) FROM #Ordenes) AS Ordenes,
            JSON_QUERY((SELECT
                CASE WHEN @VerGuia=1 THEN COUNT_BIG(guia.GuiaId) END AS ConGuia,
                CASE WHEN @VerOC=1 THEN COUNT_BIG(oc.OrdenCompraId) END AS ConOC,
                CASE WHEN @VerGuia=1 AND @VerOC=1 THEN COUNT_BIG(CASE WHEN guia.GuiaId IS NOT NULL AND oc.OrdenCompraId IS NOT NULL THEN 1 END) END AS ConAmbos
                FROM #Presupuestos AS presupuesto
                LEFT JOIN dbo.GuiaConformidad AS guia ON @VerGuia=1 AND guia.PresupuestoId=presupuesto.PresupuestoId
                LEFT JOIN dbo.OrdenCompraCliente AS oc ON @VerOC=1 AND oc.PresupuestoId=presupuesto.PresupuestoId AND oc.Estado<>N'CANCELADA'
                WHERE presupuesto.Estado IN (N'APROBADO',N'LISTA_FACTURAR',N'FACTURADA')
                FOR JSON PATH,WITHOUT_ARRAY_WRAPPER)) AS CoberturaPresupuesto,
            (SELECT COUNT_BIG(1) FROM #Presupuestos AS presupuesto WHERE NOT EXISTS(SELECT 1 FROM dbo.OrdenCompraCliente AS oc WHERE oc.PresupuestoId=presupuesto.PresupuestoId)) AS PresupuestosSinOC,
            (SELECT COUNT_BIG(1) FROM #Presupuestos AS presupuesto WHERE NOT EXISTS(SELECT 1 FROM dbo.GuiaConformidad AS guia WHERE guia.PresupuestoId=presupuesto.PresupuestoId)) AS PresupuestosSinGuia,
            (SELECT COUNT_BIG(1) FROM #Ordenes AS orden WHERE orden.Estado<>N'CANCELADA' AND orden.ReferenciaId IS NULL) AS PendientesFacturar,
            (SELECT COUNT_BIG(1) FROM #Ordenes AS orden WHERE orden.Estado<>N'CANCELADA' AND orden.ConfirmacionId IS NULL) AS SinConfirmar,
            (SELECT COUNT_BIG(1) FROM #Ordenes AS orden WHERE orden.Estado<>N'CANCELADA' AND orden.ConfirmacionId IS NOT NULL AND orden.ReferenciaId IS NULL) AS ConfirmadasSinMarcar,
            (SELECT COUNT_BIG(1) FROM #Ordenes AS orden WHERE orden.Estado<>N'CANCELADA' AND orden.ReferenciaId IS NULL AND orden.ConfirmacionId IS NOT NULL AND (orden.Estado IN(N'TRABAJO_COMPLETADO',N'CERRADA_OPERATIVAMENTE') OR orden.EstadoEjecucion=N'TERMINADA') AND orden.GuiaId IS NOT NULL) AS ListasParaMarcar,
            (SELECT COUNT_BIG(1) FROM #Ordenes AS orden WHERE orden.Estado<>N'CANCELADA' AND orden.ReferenciaId IS NOT NULL) AS Facturadas,
            JSON_QUERY(COALESCE((SELECT presupuesto.CodigoMoneda,SUM(presupuesto.Total) AS Importe,COUNT_BIG(1) AS Cantidad,SUM(CONVERT(BIGINT,CASE WHEN presupuesto.Total IS NULL THEN 1 ELSE 0 END)) AS PreciosPendientes FROM #Presupuestos AS presupuesto WHERE presupuesto.Estado<>N'CANCELADO' GROUP BY presupuesto.CodigoMoneda FOR JSON PATH,INCLUDE_NULL_VALUES),N'[]')) AS ImportesPresupuesto,
            JSON_QUERY(COALESCE((SELECT orden.CodigoMoneda,SUM(orden.Total) AS Importe,COUNT_BIG(1) AS Cantidad FROM #Ordenes AS orden WHERE orden.Estado<>N'CANCELADA' GROUP BY orden.CodigoMoneda FOR JSON PATH,INCLUDE_NULL_VALUES),N'[]')) AS ImportesOC,
            JSON_QUERY(COALESCE((SELECT movimiento.Fecha,SUM(movimiento.Presupuestos) AS Presupuestos,SUM(movimiento.Ordenes) AS Ordenes,SUM(movimiento.Confirmaciones) AS Confirmaciones,SUM(movimiento.Marcados) AS Marcados FROM
                (SELECT CONVERT(DATE,DATEADD(HOUR,-5,presupuesto.FechaRegistro)) AS Fecha,CONVERT(BIGINT,1) AS Presupuestos,CONVERT(BIGINT,0) AS Ordenes,CONVERT(BIGINT,0) AS Confirmaciones,CONVERT(BIGINT,0) AS Marcados FROM #Presupuestos AS presupuesto
                 UNION ALL SELECT CONVERT(DATE,DATEADD(HOUR,-5,orden.FechaRegistro)),CONVERT(BIGINT,0),CONVERT(BIGINT,1),CONVERT(BIGINT,0),CONVERT(BIGINT,0) FROM #Ordenes AS orden
                 UNION ALL SELECT CONVERT(DATE,DATEADD(HOUR,-5,evento.FechaRegistro)),CONVERT(BIGINT,0),CONVERT(BIGINT,0),CONVERT(BIGINT,CASE WHEN evento.Tipo=N'CONFIRMACION' THEN 1 ELSE 0 END),CONVERT(BIGINT,CASE WHEN evento.Tipo=N'FACTURADO' THEN 1 ELSE 0 END) FROM #Eventos AS evento) AS movimiento
                GROUP BY movimiento.Fecha ORDER BY movimiento.Fecha FOR JSON PATH),N'[]')) AS Movimientos
            FOR JSON PATH,WITHOUT_ARRAY_WRAPPER) AS Datos;
        DROP TABLE #Presupuestos;DROP TABLE #Ordenes;DROP TABLE #Pendientes;DROP TABLE #Eventos;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_ComprobanteHYT_Consultar.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Excluye los presupuestos eliminados.
-- Firma: FRANCO LARA | Create date: 10/11/2026 | Operaciones de provisiones de compras y comprobantes de venta. Devuelve arreglos vacíos para consultas sin coincidencias y lista clientes y proveedores activos desde la apertura de la ayuda y consulta el IGV vigente y la fecha de vencimiento. Identifica facturas sin factoring y consulta el catálogo de detracciones.
-- Firma: FRANCO LARA | Create date: 11/11/2026 | Filtra ventas con o sin factoring y devuelve la fecha de desembolso registrada en el lote y expone la detracción de ventas y su consulta por material, la orden vinculada y su confirmación vigente. Busca trabajos disponibles y presupuestos de venta por número o descripción y ofrece las facturas del cliente y los catálogos SUNAT.
-- Firma: FRANCO LARA | Create date: 12/11/2026 | Agrega documento del tercero, forma de pago y referencias autorizadas para imprimir los listados.
-- Firma: FRANCO LARA | Create date: 14/11/2026 | Expone el estado de factoring y el saldo compensado por cierre o por notas de crédito.
-- Firma: FRANCO LARA | Create date: 17/11/2026 | Busca por guía u OC y limita la precarga de ventas a presupuestos con OC pendiente de facturar. Filtra las OC pendientes por la referencia vigente y devuelve su ID para precargar la orden. Expone la versión de edición del comprobante. Devuelve las series configuradas para venta. Expone el motivo que bloquea la eliminación por pagos o factoring.
-- Firma: FRANCO LARA | Create date: 04/12/2026 | La ayuda de proveedores de compras devuelve la referencia del proveedor y busca tambien por ella.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_ComprobanteHYT_Consultar
    @UsuarioId NVARCHAR(128), @EsVenta BIT, @Id BIGINT=NULL, @Desde DATE=NULL, @Hasta DATE=NULL,
    @Tipo CHAR(2)=NULL, @Busqueda NVARCHAR(150)=NULL, @Pagina INT=1, @ClienteId BIGINT=NULL, @PresupuestoId BIGINT=NULL, @SinFactoring BIT=0, @ConFactoring BIT=NULL,
    @DetalleMateriales NVARCHAR(MAX)=NULL, @BuscarOrdenes BIT=0, @BuscarFacturas BIT=0
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,CASE WHEN @EsVenta=1 THEN N'FACTURADO.CONSULTAR' ELSE N'PAGOS_PROVEEDOR.CONSULTAR' END)=0
            THROW 51600,N'[HYT_PERMISO] No tiene permiso para esta operación.',1;
        IF @Pagina NOT BETWEEN 1 AND 100000 OR @Desde>@Hasta
            THROW 51601,N'[HYT_VALIDACION] Revisa el rango de fechas y la página.',1;
        SELECT (
            SELECT
                JSON_QUERY(CASE WHEN @EsVenta=1 THEN
                    COALESCE((SELECT serie.Tipo,serie.Serie FROM dbo.SerieComprobanteHYT AS serie ORDER BY serie.Tipo,serie.Serie FOR JSON PATH),N'[]')
                    ELSE N'[]' END) AS SeriesComprobante,                (SELECT Ruc FROM dbo.ConfiguracionHYT WHERE Id=1) AS RucHYT,
                (SELECT TOP (1) tasa.Valor FROM dbo.TasaIGV AS tasa
                    WHERE tasa.FechaDesde<=@Desde AND (tasa.FechaHasta IS NULL OR tasa.FechaHasta>@Desde)
                    ORDER BY tasa.FechaDesde DESC) AS TasaIgv,
                JSON_QUERY(COALESCE(CASE WHEN @Id IS NULL AND @Desde IS NOT NULL AND @Hasta IS NULL THEN (
                    SELECT catalogo.Codigo,catalogo.Nombre,catalogo.Porcentaje
                    FROM dbo.DetraccionCatalogoHYT AS catalogo WHERE catalogo.Activo=1 ORDER BY catalogo.Codigo FOR JSON PATH)
                END,N'[]')) AS CatalogoDetracciones,
                JSON_QUERY(COALESCE(CASE WHEN @EsVenta=1 AND @Id IS NULL AND @Desde IS NOT NULL AND @Hasta IS NULL THEN (
                    SELECT motivo.Codigo,motivo.Descripcion FROM dbo.MotivoNotaCreditoHYT AS motivo
                    ORDER BY motivo.Codigo FOR JSON PATH)
                END,N'[]')) AS MotivosNotaCredito,
                JSON_QUERY(COALESCE(CASE WHEN @Id IS NULL AND @Desde IS NOT NULL AND @Hasta IS NULL THEN (
                    SELECT unidad.Codigo,unidad.Descripcion,unidad.CodigoSunat FROM dbo.UnidadMedida AS unidad
                    WHERE unidad.Activo=1 ORDER BY unidad.Codigo FOR JSON PATH)
                END,N'[]')) AS OpcionesUnidad,
                JSON_QUERY(COALESCE(CASE WHEN @EsVenta=1 AND @BuscarFacturas=1 AND @ClienteId IS NOT NULL THEN (
                    SELECT TOP (20) CONCAT(factura.Serie,N'-',factura.Numero) AS Referencia,factura.Fecha,factura.Moneda,factura.Importe
                    FROM dbo.ComprobanteHYT AS factura
                    WHERE factura.EsVenta=1 AND factura.Tipo='01' AND factura.ClienteId=@ClienteId
                        AND factura.Serie IS NOT NULL AND factura.Numero IS NOT NULL
                        AND factura.EstadoSunat NOT IN(N'RECHAZADO',N'ANULADO',N'BAJA')
                        AND factura.Fecha BETWEEN @Desde AND @Hasta
                        AND (NULLIF(@Busqueda,N'') IS NULL OR CHARINDEX(@Busqueda,CONCAT(factura.Serie,N'-',factura.Numero))>0)
                    ORDER BY factura.Fecha DESC,factura.ComprobanteId DESC FOR JSON PATH)
                END,N'[]')) AS FacturasNotaCredito,
                JSON_QUERY(CASE WHEN @EsVenta=1 AND ISJSON(@DetalleMateriales,ARRAY)=1 THEN (
                    SELECT material.Codigo,material.Porcentaje FROM dbo.fn_ComprobanteHYT_DetraccionMaterial(@DetalleMateriales) AS material
                    FOR JSON PATH,WITHOUT_ARRAY_WRAPPER) END) AS DetraccionMaterial,
                JSON_QUERY(COALESCE(CASE WHEN @EsVenta=1 AND @BuscarOrdenes=1 AND @ClienteId IS NOT NULL THEN (
                    SELECT TOP (30) orden.OrdenCompraId,orden.NumeroOCCliente,orden.FechaEmisionOC,p.NumeroPresupuesto,
                        confirmacion.NumeroConfirmacion
                    FROM dbo.OrdenCompraCliente AS orden
                    INNER JOIN dbo.Presupuesto AS p ON p.PresupuestoId=orden.PresupuestoId AND p.ClienteId=@ClienteId
                    LEFT JOIN dbo.ConfirmacionFacturacion AS confirmacion ON confirmacion.OrdenCompraId=orden.OrdenCompraId AND confirmacion.Vigente=1
                    WHERE orden.Estado<>N'CANCELADA' AND (NULLIF(@Busqueda,N'') IS NULL
                        OR CHARINDEX(@Busqueda,orden.NumeroOCCliente)>0 OR CHARINDEX(@Busqueda,p.NumeroPresupuesto)>0
                        OR CHARINDEX(@Busqueda,confirmacion.NumeroConfirmacion)>0)
                    ORDER BY orden.FechaEmisionOC DESC,orden.OrdenCompraId DESC FOR JSON PATH) END,N'[]')) AS OpcionesOrdenCompra,
                JSON_QUERY(CASE WHEN @Id IS NULL THEN NULL ELSE (
                    SELECT CASE WHEN EXISTS(SELECT 1 FROM dbo.ComprobanteHYTPago AS pago WHERE pago.ComprobanteId=c.ComprobanteId)
                            THEN N'Tiene pagos o cancelaciones de detracción.'
                        WHEN EXISTS(SELECT 1 FROM dbo.FactoringFacturaHYT AS factura WHERE factura.ComprobanteId=c.ComprobanteId)
                            THEN N'Pertenece a un lote de factoring.' END AS MotivoEliminacion,
                        c.ComprobanteId,CONVERT(VARCHAR(18),CONVERT(BINARY(8),c.VersionFila),1) AS VersionEdicion,c.Tipo,c.Serie,c.Numero,c.Fecha,c.FechaVencimiento,c.Moneda,c.RucHYT,c.DocumentoTercero,c.NombreTercero,
                        c.ClienteId,c.ProveedorId,c.OrdenCompraId,orden.NumeroOCCliente,confirmacion.NumeroConfirmacion,c.FormaPago,c.Importe,c.ImporteDetraccion,c.DetraccionDocumento,c.MonedaDetraccion,c.CodigoDetraccion,c.PorcentajeDetraccion,catalogo.Nombre AS NombreDetraccion,
                        c.ReferenciaNota,c.MotivoNota,c.CodigoMotivoNota,c.EstadoSunat,
                        venta.SaldoPendiente,venta.ImporteAplicado AS NotaCreditoAplicada,venta.EstadoFactoring,venta.LoteId,venta.FechaDesembolso AS FactoringFechaDesembolso,CONVERT(BIT,CASE WHEN c.XmlOriginal IS NULL THEN 0 ELSE 1 END) AS Importado,
                        JSON_QUERY(c.Detalle) AS Detalle,
                        JSON_QUERY(COALESCE((SELECT pago.Fecha,pago.EsDetraccion,pago.Importe,pago.Referencia FROM dbo.ComprobanteHYTPago AS pago WHERE pago.ComprobanteId=c.ComprobanteId ORDER BY pago.Fecha,pago.PagoId FOR JSON PATH),N'[]')) AS Pagos,
                        JSON_QUERY(COALESCE((SELECT p.PresupuestoId,p.NumeroPresupuesto FROM dbo.ComprobanteHYTPresupuesto AS vinculo INNER JOIN dbo.Presupuesto AS p ON p.PresupuestoId=vinculo.PresupuestoId WHERE vinculo.ComprobanteId=c.ComprobanteId FOR JSON PATH),N'[]')) AS Presupuestos,
                        JSON_QUERY(COALESCE((SELECT costo.CostoProveedorId,p.NumeroPresupuesto,costo.Descripcion,costo.Importe FROM dbo.ComprobanteHYTCosto AS vinculo INNER JOIN dbo.CostoProveedorPresupuesto AS costo ON costo.CostoProveedorId=vinculo.CostoProveedorId INNER JOIN dbo.Presupuesto AS p ON p.PresupuestoId=costo.PresupuestoId WHERE vinculo.ComprobanteId=c.ComprobanteId FOR JSON PATH),N'[]')) AS Costos
                    FROM dbo.ComprobanteHYT AS c
                    LEFT JOIN dbo.DetraccionCatalogoHYT AS catalogo ON catalogo.Codigo=c.CodigoDetraccion
                    LEFT JOIN dbo.OrdenCompraCliente AS orden ON orden.OrdenCompraId=c.OrdenCompraId
                    LEFT JOIN dbo.ConfirmacionFacturacion AS confirmacion ON confirmacion.OrdenCompraId=orden.OrdenCompraId AND confirmacion.Vigente=1
                    OUTER APPLY dbo.fn_ComprobanteHYT_SaldoVenta(c.ComprobanteId) AS venta
                    WHERE c.EsVenta=@EsVenta AND c.ComprobanteId=@Id FOR JSON PATH,WITHOUT_ARRAY_WRAPPER)
                END) AS Documento,
                JSON_QUERY(COALESCE(CASE WHEN @Id IS NOT NULL OR @Desde IS NULL OR @Hasta IS NULL OR @BuscarFacturas=1 THEN N'[]' ELSE (
                    SELECT CASE WHEN EXISTS(SELECT 1 FROM dbo.ComprobanteHYTPago AS pago WHERE pago.ComprobanteId=c.ComprobanteId)
                            THEN N'Tiene pagos o cancelaciones de detracción.'
                        WHEN EXISTS(SELECT 1 FROM dbo.FactoringFacturaHYT AS factura WHERE factura.ComprobanteId=c.ComprobanteId)
                            THEN N'Pertenece a un lote de factoring.' END AS MotivoEliminacion,
                        c.ComprobanteId,c.Tipo,c.Serie,c.Numero,c.Fecha,c.FechaVencimiento,c.Moneda,c.NombreTercero,c.Importe,c.ImporteDetraccion,c.DetraccionDocumento,c.MonedaDetraccion,c.PorcentajeDetraccion,c.EstadoSunat,venta.LoteId,venta.FechaDesembolso AS FactoringFechaDesembolso,
                        venta.EstadoFactoring,venta.SaldoPendiente,venta.ImporteAplicado AS NotaCreditoAplicada,
                        c.DocumentoTercero,c.FormaPago,orden.NumeroOCCliente,confirmacion.NumeroConfirmacion,
                        CASE WHEN @EsVenta=1 AND dbo.fn_HYTPermiso(@UsuarioId,N'PRESUPUESTOS.CONSULTAR')=1 THEN (
                            SELECT STRING_AGG(CONVERT(NVARCHAR(MAX),presupuesto.NumeroPresupuesto),N', ')
                                WITHIN GROUP (ORDER BY presupuesto.NumeroPresupuesto)
                            FROM dbo.ComprobanteHYTPresupuesto AS vinculo
                            INNER JOIN dbo.Presupuesto AS presupuesto ON presupuesto.PresupuestoId=vinculo.PresupuestoId
                            WHERE vinculo.ComprobanteId=c.ComprobanteId
                        ) END AS PresupuestosVinculados,
                        CASE WHEN @EsVenta=0 AND dbo.fn_HYTPermiso(@UsuarioId,N'COSTOS_PROVEEDOR.CONSULTAR')=1 THEN (
                            SELECT STRING_AGG(CONVERT(NVARCHAR(MAX),trabajo.Descripcion),NCHAR(10))
                                WITHIN GROUP (ORDER BY trabajo.CostoProveedorId)
                            FROM dbo.ComprobanteHYTCosto AS vinculo
                            INNER JOIN dbo.CostoProveedorPresupuesto AS trabajo ON trabajo.CostoProveedorId=vinculo.CostoProveedorId
                            WHERE vinculo.ComprobanteId=c.ComprobanteId
                        ) END AS TrabajosVinculados,
                        COALESCE(pagos.Pagado,0) AS Pagado,COALESCE(pagos.Detraido,0) AS Detraido,COUNT_BIG(1) OVER() AS TotalFilas
                    FROM dbo.ComprobanteHYT AS c
                    OUTER APPLY dbo.fn_ComprobanteHYT_SaldoVenta(c.ComprobanteId) AS venta
                    LEFT JOIN dbo.OrdenCompraCliente AS orden ON orden.OrdenCompraId=c.OrdenCompraId
                    LEFT JOIN dbo.ConfirmacionFacturacion AS confirmacion ON confirmacion.OrdenCompraId=orden.OrdenCompraId AND confirmacion.Vigente=1
                    OUTER APPLY (SELECT SUM(CASE WHEN p.EsDetraccion=0 THEN p.Importe END) AS Pagado,SUM(CASE WHEN p.EsDetraccion=1 THEN p.Importe END) AS Detraido FROM dbo.ComprobanteHYTPago AS p WHERE p.ComprobanteId=c.ComprobanteId) AS pagos
                    WHERE c.EsVenta=@EsVenta AND c.Fecha BETWEEN @Desde AND @Hasta AND (@Tipo IS NULL OR c.Tipo=@Tipo)
                      AND (@ConFactoring IS NULL OR (@EsVenta=1 AND
                           ((@ConFactoring=1 AND venta.LoteId IS NOT NULL) OR (@ConFactoring=0 AND venta.LoteId IS NULL))))
                      AND (@ConFactoring IS NOT NULL OR @SinFactoring=0 OR (c.EsVenta=1 AND c.Tipo='01' AND c.Serie IS NOT NULL AND c.Numero IS NOT NULL AND venta.SaldoPendiente>0 AND venta.LoteId IS NULL))
                      AND (@Busqueda IS NULL OR CHARINDEX(@Busqueda,c.NombreTercero)>0 OR CHARINDEX(@Busqueda,c.DocumentoTercero)>0 OR CHARINDEX(@Busqueda,CONCAT(c.Serie,N'-',c.Numero))>0)
                    ORDER BY c.Fecha DESC,c.ComprobanteId DESC OFFSET (CONVERT(BIGINT,@Pagina)-1)*20 ROWS FETCH NEXT 20 ROWS ONLY FOR JSON PATH)
                END,N'[]')) AS Filas,
                JSON_QUERY(COALESCE(CASE WHEN @EsVenta=0 OR @ClienteId IS NULL THEN N'[]' ELSE (
                    SELECT TOP (100) p.PresupuestoId,p.NumeroPresupuesto,p.Descripcion,r.CodigoMoneda,r.Total,r.RevisionId,
                        guia.NumeroActa AS NumeroGuia,orden.OrdenCompraId,orden.NumeroOCCliente
                    FROM dbo.Presupuesto AS p
                    CROSS APPLY (SELECT TOP (1) rev.RevisionId,rev.CodigoMoneda,rev.Total,rev.Estado FROM dbo.PresupuestoRevision AS rev WHERE rev.PresupuestoId=p.PresupuestoId ORDER BY rev.NumeroRevision DESC) AS r
                    LEFT JOIN dbo.GuiaConformidad AS guia ON guia.PresupuestoId=p.PresupuestoId AND guia.Estado<>N'ANULADA'
                    LEFT JOIN dbo.OrdenCompraCliente AS orden ON orden.PresupuestoId=p.PresupuestoId AND orden.Estado<>N'CANCELADA'
                    WHERE p.FechaEliminacion IS NULL AND p.ClienteId=@ClienteId AND r.Estado<>N'CANCELADO' AND (@PresupuestoId IS NULL OR p.PresupuestoId=@PresupuestoId)
                      AND (@Id IS NOT NULL OR (
                          orden.OrdenCompraId IS NOT NULL
                          AND NOT EXISTS (
                              SELECT 1 FROM dbo.ReferenciaComprobanteExterno AS referencia
                              WHERE referencia.OrdenCompraId=orden.OrdenCompraId AND referencia.Vigente=1
                          )
                      ))
                      AND (NULLIF(@Busqueda,N'') IS NULL OR CHARINDEX(@Busqueda,p.NumeroPresupuesto)>0
                          OR CHARINDEX(@Busqueda,p.Descripcion)>0 OR CHARINDEX(@Busqueda,guia.NumeroActa)>0
                          OR CHARINDEX(@Busqueda,orden.NumeroOCCliente)>0)
                    ORDER BY p.PresupuestoId DESC FOR JSON PATH)
                END,N'[]')) AS OpcionesPresupuesto,
                JSON_QUERY(COALESCE(CASE WHEN @EsVenta=1 OR @Id IS NULL THEN N'[]' ELSE (
                    SELECT TOP (100) costo.CostoProveedorId,p.NumeroPresupuesto,costo.Descripcion,costo.Importe
                    FROM dbo.ComprobanteHYT AS c
                    INNER JOIN dbo.CostoProveedorPresupuesto AS costo ON costo.ProveedorId=c.ProveedorId AND costo.MonedaCodigo=c.Moneda
                    INNER JOIN dbo.Presupuesto AS p ON p.PresupuestoId=costo.PresupuestoId
                    WHERE c.ComprobanteId=@Id AND c.EsVenta=0
                    AND dbo.fn_HYTPermiso(@UsuarioId,N'COSTOS_PROVEEDOR.CONSULTAR')=1
                    AND (NULLIF(@Busqueda,N'') IS NULL OR CHARINDEX(@Busqueda,p.NumeroPresupuesto)>0
                        OR CHARINDEX(@Busqueda,costo.Descripcion)>0)
                    AND NOT EXISTS(SELECT 1 FROM dbo.ComprobanteHYTCosto AS v WHERE v.CostoProveedorId=costo.CostoProveedorId)
                    ORDER BY costo.CostoProveedorId DESC FOR JSON PATH)
                END,N'[]')) AS OpcionesCosto,
                JSON_QUERY(COALESCE(CASE WHEN @EsVenta=1 OR @Id IS NULL OR @Busqueda IS NULL OR LEN(@Busqueda)<2
                    OR dbo.fn_HYTPermiso(@UsuarioId,N'PRESUPUESTOS.CONSULTAR')=0 THEN N'[]' ELSE (
                    SELECT TOP (30) p.PresupuestoId,p.NumeroPresupuesto,p.Descripcion
                    FROM dbo.Presupuesto AS p WHERE p.FechaEliminacion IS NULL AND (CHARINDEX(@Busqueda,p.NumeroPresupuesto)>0 OR CHARINDEX(@Busqueda,p.Descripcion)>0)
                    ORDER BY p.PresupuestoId DESC FOR JSON PATH)
                END,N'[]')) AS OpcionesCostoPresupuesto,
                JSON_QUERY(COALESCE(CASE WHEN @EsVenta=0 OR @Busqueda IS NULL THEN N'[]' ELSE (
                    SELECT TOP (30) cliente.ClienteId,cliente.Codigo,cliente.NumeroIdentificacion AS DocumentoTercero,
                        CASE WHEN cliente.TipoEntidad=N'NATURAL' THEN CONCAT_WS(N' ',cliente.Nombres,cliente.Apellidos) ELSE cliente.RazonSocial END AS NombreTercero
                    FROM dbo.Cliente AS cliente WHERE cliente.Activo=1 AND NULLIF(cliente.NumeroIdentificacion,N'') IS NOT NULL
                      AND (@Busqueda=N'' OR CHARINDEX(@Busqueda,cliente.Codigo)>0 OR CHARINDEX(@Busqueda,cliente.NumeroIdentificacion)>0
                        OR CHARINDEX(@Busqueda,CONCAT_WS(N' ',cliente.RazonSocial,cliente.Nombres,cliente.Apellidos))>0)
                    ORDER BY cliente.Codigo FOR JSON PATH)
                END,N'[]')) AS OpcionesCliente,
                JSON_QUERY(COALESCE((
                    SELECT TOP (30) proveedor.Ruc AS DocumentoTercero,proveedor.RazonSocial AS NombreTercero,proveedor.Referencia AS ReferenciaTercero
                    FROM dbo.ProveedorHYT AS proveedor
                    WHERE @EsVenta=0 AND proveedor.Activo=1 AND @Busqueda IS NOT NULL
                        AND (@Busqueda=N'' OR CHARINDEX(@Busqueda,proveedor.Ruc)>0 OR CHARINDEX(@Busqueda,proveedor.RazonSocial)>0
                            OR CHARINDEX(@Busqueda,proveedor.Referencia)>0)
                    ORDER BY proveedor.RazonSocial,proveedor.ProveedorId FOR JSON PATH),N'[]')) AS OpcionesProveedor,
                JSON_QUERY(CASE WHEN @EsVenta=0 OR @ClienteId IS NULL THEN NULL ELSE (
                    SELECT cliente.ClienteId,cliente.NumeroIdentificacion AS DocumentoTercero,
                        CASE WHEN cliente.TipoEntidad=N'NATURAL' THEN CONCAT_WS(N' ',cliente.Nombres,cliente.Apellidos) ELSE cliente.RazonSocial END AS NombreTercero
                    FROM dbo.Cliente AS cliente WHERE cliente.ClienteId=@ClienteId AND cliente.Activo=1 FOR JSON PATH,WITHOUT_ARRAY_WRAPPER)
                END) AS Cliente
            FOR JSON PATH,WITHOUT_ARRAY_WRAPPER);
    END TRY
    BEGIN CATCH
        IF XACT_STATE()<>0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(), @ErrorSeverity=ERROR_SEVERITY(), @ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO
GRANT EXECUTE ON OBJECT::dbo.spu_ComprobanteHYT_Consultar TO hyt_app_executor;
GO

-- Fuente: StoreProcedure/spu_ComprobanteHYT_Guardar.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Excluye los presupuestos eliminados.
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Fija ANSI_NULLS y QUOTED_IDENTIFIER al instalar el procedimiento para evitar el error 1934.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Protege los datos financieros de facturas con cobros registrados. Usa el correlativo de clientes para el alta desde comprobantes.
-- Firma: FRANCO LARA | Create date: 17/11/2026 | Permite editar ventas con versión de fila, conserva XML y audita los cambios. Extiende edición a compras, protege saldos y valida las series configuradas de venta.
-- Firma: FRANCO LARA | Create date: 10/11/2026 | Operaciones de provisiones y ventas. Admite carga atómica y alta de clientes desde XML y conserva la fecha de vencimiento y calcula la detracción manual con el catálogo de FralseCont y admite depósito en otra moneda con equivalente calculado.
-- Firma: FRANCO LARA | Create date: 11/11/2026 | Calcula la detracción de ventas por materiales o conserva los datos declarados en XML y vincula la orden de compra del cliente y valida la factura y el motivo SUNAT en notas de crédito manuales de venta.
-- Firma: FRANCO LARA | Create date: 14/11/2026 | Verifica la moneda de la factura referenciada por una NC manual.
USE [SistemaWebHYT];
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
CREATE OR ALTER PROCEDURE dbo.spu_ComprobanteHYT_Guardar
    @UsuarioId NVARCHAR(128), @EsVenta BIT, @Datos NVARCHAR(MAX), @Id BIGINT=NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,CASE WHEN @EsVenta=1 THEN N'FACTURADO.EDITAR' ELSE N'PAGOS_PROVEEDOR.EDITAR' END)=0
            THROW 51600,N'[HYT_PERMISO] No tiene permiso para esta operación.',1;
        IF ISJSON(@Datos)<>1 OR @Datos IS NULL
            THROW 51601,N'[HYT_VALIDACION] Datos del comprobante inválidos.',1;
        DECLARE @RucHYT NVARCHAR(20),@Tercero NVARCHAR(30),@Nombre NVARCHAR(180),@Tipo CHAR(2),@Serie NVARCHAR(30),@Numero NVARCHAR(50),
            @Fecha DATE,@FechaVencimiento DATE,@Moneda NVARCHAR(3),@Forma NVARCHAR(30),@Importe DECIMAL(18,2),@Detalle NVARCHAR(MAX),@Xml NVARCHAR(MAX),
            @Detraccion DECIMAL(18,2),@MonedaDetraccion NVARCHAR(3),@CodigoDetraccion NVARCHAR(30),@Ref NVARCHAR(100),@Motivo NVARCHAR(300),@CodigoMotivo NVARCHAR(4000),
            @ClienteId BIGINT,@ProveedorId BIGINT,@Presupuestos NVARCHAR(MAX),@RucDocumento NVARCHAR(20),@DetraccionDocumento DECIMAL(18,2),@PorcentajeDetraccion DECIMAL(7,4),@OrdenCompraId BIGINT;
        SELECT @Tipo=Tipo,@Serie=NULLIF(Serie,N''),@Numero=NULLIF(Numero,N''),@Fecha=Fecha,@FechaVencimiento=FechaVencimiento,@Moneda=Moneda,@Forma=FormaPago,@Importe=Importe,
            @Detalle=Detalle,@Xml=XmlOriginal,@Detraccion=ImporteDetraccion,@MonedaDetraccion=MonedaDetraccion,@CodigoDetraccion=NULLIF(TRIM(CodigoDetraccion),N''),@PorcentajeDetraccion=PorcentajeDetraccion,@OrdenCompraId=OrdenCompraId,
            @Ref=ReferenciaNota,@Motivo=MotivoNota,@CodigoMotivo=CodigoMotivoNota,@Tercero=DocumentoTercero,@Nombre=NombreTercero,@Presupuestos=Presupuestos,@RucDocumento=RucHYT
        FROM OPENJSON(@Datos) WITH (
            Tipo CHAR(2),Serie NVARCHAR(30),Numero NVARCHAR(50),Fecha DATE,FechaVencimiento DATE,Moneda NVARCHAR(3),FormaPago NVARCHAR(30),Importe DECIMAL(18,2),
            Detalle NVARCHAR(MAX) AS JSON,XmlOriginal NVARCHAR(MAX),ImporteDetraccion DECIMAL(18,2),MonedaDetraccion NVARCHAR(3),CodigoDetraccion NVARCHAR(30),PorcentajeDetraccion DECIMAL(7,4),OrdenCompraId BIGINT,
            ReferenciaNota NVARCHAR(100),MotivoNota NVARCHAR(300),CodigoMotivoNota NVARCHAR(4000),DocumentoTercero NVARCHAR(30),NombreTercero NVARCHAR(180),
            Presupuestos NVARCHAR(MAX) AS JSON,RucHYT NVARCHAR(20));
        IF @CodigoMotivo IS NOT NULL AND (LEN(@CodigoMotivo)<>2 OR @CodigoMotivo COLLATE Latin1_General_100_BIN2 LIKE N'%[^0-9]%')
            THROW 51601,N'[HYT_VALIDACION] El código de motivo de la nota de crédito debe tener dos dígitos.',1;
        IF @EsVenta=1 AND @Tipo='07' AND @Xml IS NULL
        BEGIN
            SET @Motivo=NULL;
            SELECT @Motivo=motivo.Descripcion FROM dbo.MotivoNotaCreditoHYT AS motivo WHERE motivo.Codigo=@CodigoMotivo;
            IF @Motivo IS NULL
                THROW 51601,N'[HYT_VALIDACION] Selecciona un motivo SUNAT para la nota de crédito.',1;
        END;
        IF @Xml IS NULL
        BEGIN
            SET @PorcentajeDetraccion=NULL;
            IF @EsVenta=1 AND @Tipo='01' AND ISJSON(@Detalle,ARRAY)=1
                SELECT @CodigoDetraccion=material.Codigo,@PorcentajeDetraccion=material.Porcentaje
                FROM dbo.fn_ComprobanteHYT_DetraccionMaterial(@Detalle) AS material;
            IF @EsVenta=1 AND @Tipo<>'01' SET @CodigoDetraccion=NULL;

            IF @CodigoDetraccion IS NOT NULL AND @PorcentajeDetraccion IS NULL
            BEGIN
                SET @PorcentajeDetraccion=NULL;
                SELECT @PorcentajeDetraccion=catalogo.Porcentaje FROM dbo.DetraccionCatalogoHYT AS catalogo
                    WHERE catalogo.Codigo=@CodigoDetraccion AND catalogo.Activo=1;
                IF @PorcentajeDetraccion IS NULL
                    THROW 51601,N'[HYT_VALIDACION] Selecciona un código de detracción activo del catálogo.',1;
            END;
            SET @PorcentajeDetraccion=COALESCE(@PorcentajeDetraccion,0);
            SET @DetraccionDocumento=ROUND(@Importe*@PorcentajeDetraccion/100,2);
            IF @EsVenta=1 OR @CodigoDetraccion IS NULL OR @MonedaDetraccion IS NULL OR @MonedaDetraccion=@Moneda
            BEGIN
                SET @Detraccion=@DetraccionDocumento;
                SET @MonedaDetraccion=@Moneda;
            END
            ELSE IF COALESCE(@Detraccion,0)<=0
                THROW 51601,N'[HYT_VALIDACION] Indica el importe a depositar en la moneda de la detracción.',1;
        END;
        ELSE
        BEGIN
            SET @DetraccionDocumento=COALESCE(TRY_CONVERT(DECIMAL(18,2),JSON_VALUE(@Datos,N'$.DetraccionDocumento')),
                CASE WHEN @Detraccion=0 THEN 0 WHEN @MonedaDetraccion=@Moneda THEN @Detraccion END);
            IF @EsVenta=1
            BEGIN
                IF @PorcentajeDetraccion IS NULL AND @Tipo='01'
                    SELECT @PorcentajeDetraccion=catalogo.Porcentaje FROM dbo.DetraccionCatalogoHYT AS catalogo
                    WHERE catalogo.Codigo=@CodigoDetraccion;
                SET @PorcentajeDetraccion=COALESCE(@PorcentajeDetraccion,
                    TRY_CONVERT(DECIMAL(7,4),100*@DetraccionDocumento/NULLIF(@Importe,0)),0);
                IF @Tipo='01' AND @Detraccion=0 AND @PorcentajeDetraccion>0
                BEGIN
                    SET @DetraccionDocumento=ROUND(@Importe*@PorcentajeDetraccion/100,2);
                    SET @Detraccion=@DetraccionDocumento;
                    SET @MonedaDetraccion=@Moneda;
                END;
            END;
        END;
        IF @Tipo IS NULL OR @Tipo NOT IN ('01','03','07') OR @Fecha IS NULL OR @Moneda IS NULL OR @Moneda NOT IN(N'PEN',N'USD')
            OR @Forma IS NULL OR @Forma NOT IN(N'Contado',N'Crédito',N'No indicada')
            OR @Tercero IS NULL OR LEN(@Tercero)=0 OR (@EsVenta=0 AND (LEN(@Tercero)<>11 OR @Tercero LIKE N'%[^0-9]%'))
            OR (@EsVenta=0 AND NULLIF(@Nombre,N'') IS NULL)
            OR @Importe IS NULL OR @Importe<0 OR @Detalle IS NULL OR NOT EXISTS(SELECT 1 FROM OPENJSON(@Detalle))
            OR (@Tipo='07' AND (NULLIF(@Ref,N'') IS NULL OR NULLIF(@Motivo,N'') IS NULL))
            OR ((@EsVenta=0 OR @Xml IS NOT NULL) AND (@Serie IS NULL OR @Numero IS NULL))
            OR (@Serie IS NULL AND @Numero IS NOT NULL) OR (@Numero IS NULL AND @Serie IS NOT NULL)
            OR @Detraccion IS NULL OR @Detraccion<0 OR @MonedaDetraccion IS NULL OR @MonedaDetraccion NOT IN(N'PEN',N'USD')
            OR @PorcentajeDetraccion NOT BETWEEN 0 AND 100
            OR @DetraccionDocumento IS NULL OR @DetraccionDocumento<0 OR @DetraccionDocumento>@Importe
            OR (@Detraccion>0 AND @DetraccionDocumento<=0)
            OR (@MonedaDetraccion=@Moneda AND @DetraccionDocumento<>@Detraccion)
            THROW 51601,N'[HYT_VALIDACION] Revisa los datos y el detalle del comprobante.',1;
        IF (SELECT COUNT(1) FROM OPENJSON(@Detalle))>500 OR EXISTS (
            SELECT 1 FROM OPENJSON(@Detalle) WITH(Descripcion NVARCHAR(MAX),Unidad NVARCHAR(MAX),Cantidad DECIMAL(19,6),Precio DECIMAL(19,6),Importe DECIMAL(19,6)) AS linea
            WHERE NULLIF(LTRIM(RTRIM(linea.Descripcion)),N'') IS NULL OR LEN(linea.Descripcion)>1500
                OR NULLIF(LTRIM(RTRIM(linea.Unidad)),N'') IS NULL OR LEN(linea.Unidad)>30
                OR linea.Cantidad IS NULL OR linea.Cantidad<0 OR linea.Precio IS NULL OR linea.Precio<0 OR linea.Importe IS NULL OR linea.Importe<0)
            THROW 51601,N'[HYT_VALIDACION] Revisa las partidas del comprobante.',1;
        DECLARE @OperacionRegistro UNIQUEIDENTIFIER=COALESCE(TRY_CONVERT(UNIQUEIDENTIFIER,JSON_VALUE(@Datos,N'$.OperacionId')),NEWID()),
            @Huella VARBINARY(32)=HASHBYTES('SHA2_256',@Datos),@Existente BIGINT;
        DECLARE @TokenEdicion NVARCHAR(4000)=JSON_VALUE(@Datos,N'$.VersionEdicion');
        DECLARE @VersionEdicion BINARY(8)=TRY_CONVERT(BINARY(8),@TokenEdicion,1);
        DECLARE @EsEdicion BIT=CASE WHEN @TokenEdicion IS NULL THEN 0 ELSE 1 END;
        IF @EsEdicion=1 AND (@Id IS NULL OR @Xml IS NOT NULL OR LEN(@TokenEdicion)<>18 OR @VersionEdicion IS NULL)
            THROW 51601,N'[HYT_VALIDACION] Vuelve a abrir el comprobante para editarlo.',1;
        IF @EsEdicion=1 AND @FechaVencimiento<@Fecha
            THROW 51601,N'[HYT_VALIDACION] El vencimiento no puede ser anterior a la fecha de emisión.',1;
        DECLARE @Anterior NVARCHAR(MAX),@Nuevo NVARCHAR(MAX);
        BEGIN TRANSACTION;
        IF @Id IS NULL
        BEGIN
            SELECT @Existente=ComprobanteId FROM dbo.ComprobanteHYT WITH(UPDLOCK,HOLDLOCK) WHERE OperacionId=@OperacionRegistro;
            IF @Existente IS NOT NULL
            BEGIN
                IF NOT EXISTS(SELECT 1 FROM dbo.ComprobanteHYT WHERE ComprobanteId=@Existente AND Huella=@Huella AND UsuarioRegistro=@UsuarioId AND EsVenta=@EsVenta)
                    THROW 51601,N'[HYT_VALIDACION] La operación ya se utilizó con otros datos.',1;
                COMMIT TRANSACTION;
                SELECT @Existente;
                RETURN;
            END
        END;
        SELECT @RucHYT=Ruc FROM dbo.ConfiguracionHYT WITH(HOLDLOCK) WHERE Id=1;
        IF @RucHYT IS NULL OR LEN(@RucHYT)<>11 OR @RucHYT LIKE N'%[^0-9]%' OR @Tercero=@RucHYT OR (@Xml IS NOT NULL AND (@RucDocumento IS NULL OR @RucDocumento<>@RucHYT))
            THROW 51601,N'[HYT_VALIDACION] El RUC de HYT debe coincidir con la configuración y figurar como emisor de ventas o receptor de compras.',1;
        IF @EsVenta=1
        BEGIN
            IF @Xml IS NOT NULL AND @Id IS NULL
            BEGIN
                DECLARE @BloqueoCliente INT;
                EXEC @BloqueoCliente=sys.sp_getapplock @Resource=N'HYT:Codigo:Cliente',@LockMode=N'Exclusive',@LockOwner=N'Transaction',@LockTimeout=10000;
                IF @BloqueoCliente<0 THROW 51601,N'[HYT_VALIDACION] No se pudo consultar el cliente. Inténtalo nuevamente.',1;
            END;
            SELECT TOP (1) @ClienteId=cliente.ClienteId,
                @Nombre=COALESCE(NULLIF(@Nombre,N''),CASE WHEN cliente.TipoEntidad=N'NATURAL' THEN CONCAT_WS(N' ',cliente.Nombres,cliente.Apellidos) ELSE cliente.RazonSocial END)
            FROM dbo.Cliente AS cliente WITH(HOLDLOCK) WHERE cliente.NumeroIdentificacion=@Tercero AND cliente.Activo=1 ORDER BY cliente.ClienteId;
            IF @ClienteId IS NULL AND @Xml IS NOT NULL AND @Id IS NULL AND NOT EXISTS(
                SELECT 1 FROM dbo.Cliente WHERE NumeroIdentificacion=@Tercero)
            BEGIN
                IF NULLIF(LTRIM(RTRIM(@Nombre)),N'') IS NULL
                    THROW 51601,N'[HYT_VALIDACION] El XML debe identificar el nombre del cliente nuevo.',1;
                DECLARE @Codigo NVARCHAR(40),@Secuencia NVARCHAR(20),@TipoIdentificacion NVARCHAR(20),
                    @Juridica BIT=0,@Separador INT=CHARINDEX(N' ',@Nombre);
                IF @Tercero NOT LIKE N'%[^0-9]%' AND LEN(@Tercero)=11
                BEGIN
                    SET @TipoIdentificacion=N'RUC';
                    IF LEFT(@Tercero,1)<>N'1' SET @Juridica=1;
                END;
                IF @Tercero NOT LIKE N'%[^0-9]%' AND LEN(@Tercero)=8 SET @TipoIdentificacion=N'DNI';
                IF @Juridica=0 AND (@Separador<2 OR @Separador>151 OR LEN(LTRIM(SUBSTRING(@Nombre,@Separador+1,180))) NOT BETWEEN 1 AND 150)
                    THROW 51601,N'[HYT_VALIDACION] El XML debe contener el nombre completo del cliente nuevo.',1;
                WHILE 1=1
                BEGIN
                    SET @Secuencia=CONVERT(NVARCHAR(20),NEXT VALUE FOR dbo.SecuenciaCodigoCliente);
                    SET @Codigo=N'CLI-'+REPLICATE(N'0',CASE WHEN LEN(@Secuencia)<6 THEN 6-LEN(@Secuencia) ELSE 0 END)+@Secuencia;
                    IF NOT EXISTS(SELECT 1 FROM dbo.Cliente WHERE Codigo=@Codigo) BREAK;
                END;
                INSERT INTO dbo.Cliente(Codigo,TipoEntidad,TipoIdentificacion,NumeroIdentificacion,RazonSocial,Nombres,Apellidos,UsuarioRegistro)
                VALUES(@Codigo,CASE WHEN @Juridica=1 THEN N'JURIDICA' ELSE N'NATURAL' END,@TipoIdentificacion,@Tercero,
                    CASE WHEN @Juridica=1 THEN @Nombre END,CASE WHEN @Juridica=0 THEN LEFT(@Nombre,@Separador-1) END,
                    CASE WHEN @Juridica=0 THEN LTRIM(SUBSTRING(@Nombre,@Separador+1,180)) END,@UsuarioId);
                SET @ClienteId=SCOPE_IDENTITY();
                DECLARE @RegistroCliente NVARCHAR(50)=CONVERT(NVARCHAR(50),@ClienteId),@OperacionCliente UNIQUEIDENTIFIER=NEWID();
                EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@OperacionCliente,N'Cliente',@RegistroCliente,N'CREAR';
            END;
            IF @ClienteId IS NULL THROW 51601,N'[HYT_VALIDACION] El cliente del comprobante debe existir y estar activo.',1;
            IF EXISTS(SELECT 1 FROM OPENJSON(@Presupuestos) AS seleccionado LEFT JOIN dbo.Presupuesto AS p WITH (HOLDLOCK) ON p.FechaEliminacion IS NULL AND p.PresupuestoId=TRY_CONVERT(BIGINT,seleccionado.value)
                WHERE p.PresupuestoId IS NULL OR p.ClienteId<>@ClienteId)
                THROW 51601,N'[HYT_VALIDACION] Los presupuestos deben pertenecer al cliente del comprobante.',1;
        END
        ELSE
        BEGIN
            SELECT @ProveedorId=ProveedorId FROM dbo.ProveedorHYT WITH(UPDLOCK,HOLDLOCK) WHERE Ruc=CONVERT(VARCHAR(11),@Tercero);
            IF @ProveedorId IS NULL
            BEGIN
                INSERT INTO dbo.ProveedorHYT(Ruc,RazonSocial) VALUES(@Tercero,@Nombre);
                SET @ProveedorId=SCOPE_IDENTITY();
            END
        END;
        IF @EsVenta=1 AND @Tipo='07' AND @Xml IS NULL AND NOT EXISTS (
            SELECT 1 FROM dbo.ComprobanteHYT AS factura WITH(HOLDLOCK)
            WHERE factura.EsVenta=1 AND factura.Tipo='01' AND factura.ClienteId=@ClienteId AND factura.Moneda=@Moneda
                AND (@Id IS NULL OR factura.ComprobanteId<>@Id)
                AND factura.Serie IS NOT NULL AND factura.Numero IS NOT NULL
                AND factura.EstadoSunat NOT IN(N'RECHAZADO',N'ANULADO',N'BAJA')
                AND CONCAT(factura.Serie,N'-',factura.Numero)=@Ref)
            THROW 51601,N'[HYT_VALIDACION] Selecciona una factura emitida del cliente en la misma moneda.',1;

        IF @OrdenCompraId IS NOT NULL AND (@EsVenta=0 OR NOT EXISTS (
            SELECT 1 FROM dbo.OrdenCompraCliente AS orden WITH(HOLDLOCK)
            INNER JOIN dbo.Presupuesto AS p ON p.PresupuestoId=orden.PresupuestoId
            WHERE orden.OrdenCompraId=@OrdenCompraId AND p.ClienteId=@ClienteId AND orden.Estado<>N'CANCELADA'))
            THROW 51601,N'[HYT_VALIDACION] Selecciona una orden de compra vigente del cliente.',1;

        IF @Serie IS NOT NULL AND EXISTS(SELECT 1 FROM dbo.ComprobanteHYT WITH(UPDLOCK,HOLDLOCK)
            WHERE EsVenta=@EsVenta AND RucHYT=@RucHYT AND DocumentoTercero=@Tercero AND Tipo=@Tipo AND Serie=@Serie AND Numero=@Numero
            AND (@Id IS NULL OR ComprobanteId<>@Id))
            THROW 51601,N'[HYT_VALIDACION] El comprobante ya se registró.',1;
        IF @EsVenta=1 AND @Xml IS NULL AND @Serie IS NOT NULL
            AND EXISTS (SELECT 1 FROM dbo.SerieComprobanteHYT WITH(HOLDLOCK) WHERE Tipo=@Tipo)
            AND NOT EXISTS (SELECT 1 FROM dbo.SerieComprobanteHYT WITH(HOLDLOCK) WHERE Tipo=@Tipo AND Serie=@Serie)
            AND NOT EXISTS (SELECT 1 FROM dbo.ComprobanteHYT WHERE ComprobanteId=@Id AND Tipo=@Tipo AND Serie=@Serie)
            THROW 51601,N'[HYT_VALIDACION] Selecciona una serie configurada para este tipo de comprobante.',1;

        IF @EsEdicion=1
        BEGIN
            SELECT @Anterior=(SELECT actual.Tipo,actual.Serie,actual.Numero,actual.Fecha,actual.FechaVencimiento,
                actual.Moneda,actual.ProveedorId,actual.ClienteId,actual.OrdenCompraId,actual.FormaPago,actual.Importe,
                actual.CodigoDetraccion,actual.ReferenciaNota,actual.CodigoMotivoNota,JSON_QUERY(actual.Detalle) AS Detalle,
                JSON_QUERY((SELECT vinculo.PresupuestoId FROM dbo.ComprobanteHYTPresupuesto AS vinculo
                    WHERE vinculo.ComprobanteId=actual.ComprobanteId FOR JSON PATH)) AS Presupuestos
                FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES)
            FROM dbo.ComprobanteHYT AS actual WITH(UPDLOCK,HOLDLOCK)
            WHERE actual.ComprobanteId=@Id AND actual.EsVenta=@EsVenta AND actual.VersionFila=@VersionEdicion;
            IF @Anterior IS NULL
                THROW 51601,N'[HYT_CONCURRENCIA] El comprobante cambió. Vuelve a abrirlo antes de guardar.',1;
            IF EXISTS (
                SELECT 1 FROM dbo.ComprobanteHYT AS actual
                INNER JOIN dbo.ComprobanteHYT AS nota WITH(UPDLOCK,HOLDLOCK)
                    ON nota.EsVenta=1 AND nota.Tipo='07' AND nota.ClienteId=actual.ClienteId
                    AND nota.RucHYT=actual.RucHYT AND nota.Moneda=actual.Moneda
                    AND LTRIM(RTRIM(nota.ReferenciaNota))=CONCAT(actual.Serie,N'-',actual.Numero)
                WHERE actual.ComprobanteId=@Id AND actual.Tipo IN ('01','03') AND actual.Serie IS NOT NULL
                    AND (actual.Tipo<>@Tipo OR actual.Serie<>ISNULL(@Serie,N'') OR actual.Numero<>ISNULL(@Numero,N'')
                         OR actual.ClienteId<>@ClienteId OR actual.Moneda<>@Moneda)
            )
                THROW 51601,N'[HYT_VALIDACION] El comprobante tiene notas de crédito vinculadas. Conserva su tipo, numeración, cliente y moneda.',1;
            IF @EsVenta=1 AND EXISTS(SELECT 1 FROM dbo.CobranzaAplicacionHYT WHERE ComprobanteId=@Id)
                AND EXISTS(SELECT 1 FROM dbo.ComprobanteHYT AS actual WHERE actual.ComprobanteId=@Id
                    AND (actual.Tipo<>@Tipo OR ISNULL(actual.Serie,N'')<>ISNULL(@Serie,N'')
                        OR ISNULL(actual.Numero,N'')<>ISNULL(@Numero,N'') OR actual.ClienteId<>@ClienteId
                        OR actual.Moneda<>@Moneda OR actual.Importe<>@Importe OR actual.DetraccionDocumento<>@DetraccionDocumento
                        OR actual.Fecha<>@Fecha))
                THROW 51601,N'[HYT_VALIDACION] La factura tiene cobros. Conserva su identificacion e importes.',1;
            IF @EsVenta=0
            BEGIN
                IF EXISTS(SELECT 1 FROM dbo.ComprobanteHYTPago WHERE ComprobanteId=@Id)
                    AND EXISTS(SELECT 1 FROM dbo.ComprobanteHYT AS actual WHERE actual.ComprobanteId=@Id
                        AND (actual.ProveedorId<>@ProveedorId OR actual.Moneda<>@Moneda
                            OR actual.MonedaDetraccion<>@MonedaDetraccion OR @Tipo='07'))
                    THROW 51601,N'[HYT_VALIDACION] El comprobante tiene pagos. Conserva el proveedor, las monedas y un tipo que admita pagos.',1;
                IF EXISTS (SELECT 1 FROM dbo.ComprobanteHYTPago AS pago WHERE pago.ComprobanteId=@Id
                    GROUP BY pago.EsDetraccion HAVING SUM(pago.Importe)>CASE WHEN pago.EsDetraccion=1 THEN @Detraccion ELSE @Importe-@DetraccionDocumento END)
                    THROW 51601,N'[HYT_VALIDACION] El importe corregido no puede ser menor que los pagos ya registrados.',1;
                IF EXISTS (SELECT 1 FROM dbo.ComprobanteHYTCosto AS vinculo
                    INNER JOIN dbo.CostoProveedorPresupuesto AS costo ON costo.CostoProveedorId=vinculo.CostoProveedorId
                    WHERE vinculo.ComprobanteId=@Id AND (costo.ProveedorId<>@ProveedorId OR costo.MonedaCodigo<>@Moneda))
                    THROW 51601,N'[HYT_VALIDACION] Los trabajos vinculados deben corresponder al proveedor y moneda del comprobante.',1;
            END;
            UPDATE dbo.ComprobanteHYT SET Tipo=@Tipo,Serie=@Serie,Numero=@Numero,Fecha=@Fecha,FechaVencimiento=@FechaVencimiento,
                Moneda=@Moneda,DocumentoTercero=@Tercero,NombreTercero=@Nombre,ProveedorId=@ProveedorId,ClienteId=@ClienteId,OrdenCompraId=@OrdenCompraId,
                FormaPago=@Forma,Importe=@Importe,Detalle=@Detalle,CodigoDetraccion=@CodigoDetraccion,
                PorcentajeDetraccion=@PorcentajeDetraccion,ImporteDetraccion=@Detraccion,
                DetraccionDocumento=@DetraccionDocumento,MonedaDetraccion=@MonedaDetraccion,
                ReferenciaNota=@Ref,MotivoNota=@Motivo,CodigoMotivoNota=@CodigoMotivo
            WHERE ComprobanteId=@Id;
            IF @EsVenta=1
            DELETE vinculo FROM dbo.ComprobanteHYTPresupuesto AS vinculo
            WHERE vinculo.ComprobanteId=@Id AND NOT EXISTS (
                SELECT 1 FROM OPENJSON(@Presupuestos) AS elegido WHERE TRY_CONVERT(BIGINT,elegido.value)=vinculo.PresupuestoId
            );
            SET @Nuevo=(SELECT @Tipo AS Tipo,@Serie AS Serie,@Numero AS Numero,@Fecha AS Fecha,@FechaVencimiento AS FechaVencimiento,
                @Moneda AS Moneda,@ClienteId AS ClienteId,@OrdenCompraId AS OrdenCompraId,@Forma AS FormaPago,@Importe AS Importe,
                @CodigoDetraccion AS CodigoDetraccion,@Ref AS ReferenciaNota,@CodigoMotivo AS CodigoMotivoNota,
                JSON_QUERY(@Detalle) AS Detalle,JSON_QUERY(@Presupuestos) AS Presupuestos
                FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES);
        END
        ELSE
        IF @Id IS NULL
        BEGIN
            INSERT INTO dbo.ComprobanteHYT(OperacionId,Huella,EsVenta,Tipo,Serie,Numero,Fecha,FechaVencimiento,Moneda,RucHYT,DocumentoTercero,NombreTercero,ProveedorId,ClienteId,OrdenCompraId,FormaPago,Importe,
                Detalle,ImporteDetraccion,DetraccionDocumento,MonedaDetraccion,CodigoDetraccion,PorcentajeDetraccion,ReferenciaNota,MotivoNota,CodigoMotivoNota,XmlOriginal,UsuarioRegistro)
            VALUES(@OperacionRegistro,@Huella,@EsVenta,@Tipo,@Serie,@Numero,@Fecha,@FechaVencimiento,@Moneda,@RucHYT,@Tercero,@Nombre,@ProveedorId,@ClienteId,@OrdenCompraId,@Forma,@Importe,
                @Detalle,@Detraccion,@DetraccionDocumento,@MonedaDetraccion,@CodigoDetraccion,@PorcentajeDetraccion,@Ref,@Motivo,@CodigoMotivo,@Xml,@UsuarioId);
            SET @Id=SCOPE_IDENTITY();
        END
        ELSE
        BEGIN
            UPDATE dbo.ComprobanteHYT SET Tipo=@Tipo,Serie=@Serie,Numero=@Numero,Fecha=@Fecha,FechaVencimiento=COALESCE(@FechaVencimiento,FechaVencimiento),Moneda=@Moneda,FormaPago=@Forma,Importe=@Importe,
                Detalle=@Detalle,ReferenciaNota=@Ref,MotivoNota=@Motivo,CodigoMotivoNota=COALESCE(@CodigoMotivo,CodigoMotivoNota),XmlOriginal=@Xml,CodigoDetraccion=@CodigoDetraccion,
                OrdenCompraId=COALESCE(@OrdenCompraId,OrdenCompraId),
                PorcentajeDetraccion=@PorcentajeDetraccion,ImporteDetraccion=@Detraccion,DetraccionDocumento=@DetraccionDocumento,MonedaDetraccion=@MonedaDetraccion
            WHERE ComprobanteId=@Id AND EsVenta=1 AND @EsVenta=1 AND XmlOriginal IS NULL AND Serie IS NULL AND @Xml IS NOT NULL
                AND ClienteId=@ClienteId AND RucHYT=@RucHYT AND Tipo=@Tipo AND Moneda=@Moneda;
            IF @@ROWCOUNT=0 THROW 51601,N'[HYT_VALIDACION] Solo puedes completar un borrador con XML del mismo cliente, tipo y moneda.',1;
        END;
        IF @EsVenta=1
            INSERT INTO dbo.ComprobanteHYTPresupuesto(ComprobanteId,PresupuestoId)
            SELECT DISTINCT @Id,CONVERT(BIGINT,seleccionado.value) FROM OPENJSON(@Presupuestos) AS seleccionado
            WHERE NOT EXISTS(SELECT 1 FROM dbo.ComprobanteHYTPresupuesto AS vinculo WHERE vinculo.ComprobanteId=@Id AND vinculo.PresupuestoId=TRY_CONVERT(BIGINT,seleccionado.value));
        DECLARE @Registro NVARCHAR(50)=CONVERT(NVARCHAR(50),@Id),@Operacion UNIQUEIDENTIFIER=NEWID();
        DECLARE @Accion NVARCHAR(40)=CASE WHEN @EsEdicion=1 THEN N'EDITAR' ELSE N'REGISTRAR' END;
        DECLARE @Cambios NVARCHAR(MAX)=CASE WHEN @EsEdicion=1 THEN (
            SELECT JSON_QUERY(@Anterior) AS Anterior,JSON_QUERY(@Nuevo) AS Nuevo FOR JSON PATH,WITHOUT_ARRAY_WRAPPER
        ) END;
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@Operacion,N'ComprobanteHYT',@Registro,@Accion,@CambiosJson=@Cambios;
        COMMIT TRANSACTION;
        SELECT @Id;
    END TRY
    BEGIN CATCH
        IF XACT_STATE()<>0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(), @ErrorSeverity=ERROR_SEVERITY(), @ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO
GRANT EXECUTE ON OBJECT::dbo.spu_ComprobanteHYT_Guardar TO hyt_app_executor;
GO

-- Fuente: StoreProcedure/spu_ComprobanteHYT_Vincular.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Excluye los presupuestos eliminados.
-- Firma: FRANCO LARA | Create date: 17/11/2026 | Invalida la versión de edición al agregar presupuestos vinculados.
-- Firma: FRANCO LARA | Create date: 10/11/2026 | Operaciones de provisiones de compras y comprobantes de venta.
-- Firma: FRANCO LARA | Create date: 11/11/2026 | Asocia o retira la orden de compra de una venta registrada.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_ComprobanteHYT_Vincular
    @UsuarioId NVARCHAR(128), @EsVenta BIT, @Id BIGINT, @Ids NVARCHAR(MAX)=NULL,
    @OperacionId UNIQUEIDENTIFIER=NULL, @PresupuestoId BIGINT=NULL, @Descripcion NVARCHAR(300)=NULL, @Importe DECIMAL(18,2)=NULL,
    @ActualizarOrdenCompra BIT=0,@OrdenCompraId BIGINT=NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,CASE WHEN @EsVenta=1 THEN N'FACTURADO.EDITAR' ELSE N'PAGOS_PROVEEDOR.EDITAR' END)=0
            THROW 51600,N'[HYT_PERMISO] No tiene permiso para esta operación.',1;
        IF @@TRANCOUNT<>0 THROW 51601,N'[HYT_VALIDACION] Transacción externa inválida.',1;
        BEGIN TRANSACTION;
        DECLARE @Cliente BIGINT,@Proveedor BIGINT,@Moneda NVARCHAR(3),@Documento NVARCHAR(100),@Total DECIMAL(18,2);
        SELECT @Cliente=ClienteId,@Proveedor=ProveedorId,@Moneda=Moneda,@Documento=CONCAT(Serie,N'-',Numero),@Total=Importe
        FROM dbo.ComprobanteHYT WITH(UPDLOCK,HOLDLOCK) WHERE ComprobanteId=@Id AND EsVenta=@EsVenta;
        IF @Moneda IS NULL THROW 51601,N'[HYT_VALIDACION] No se encontró el comprobante.',1;
        IF @ActualizarOrdenCompra=1
        BEGIN
            IF @EsVenta<>1 OR (@OrdenCompraId IS NOT NULL AND NOT EXISTS (
                SELECT 1 FROM dbo.OrdenCompraCliente AS orden WITH(HOLDLOCK)
                INNER JOIN dbo.Presupuesto AS p ON p.PresupuestoId=orden.PresupuestoId
                WHERE orden.OrdenCompraId=@OrdenCompraId AND p.ClienteId=@Cliente AND orden.Estado<>N'CANCELADA'))
                THROW 51601,N'[HYT_VALIDACION] Selecciona una orden de compra vigente del cliente.',1;
            UPDATE dbo.ComprobanteHYT SET OrdenCompraId=@OrdenCompraId WHERE ComprobanteId=@Id;
        END
        ELSE IF @EsVenta=1
        BEGIN
            IF NOT EXISTS(SELECT 1 FROM OPENJSON(@Ids)) OR EXISTS(
                SELECT 1 FROM OPENJSON(@Ids) AS elegido LEFT JOIN dbo.Presupuesto AS p WITH (HOLDLOCK) ON p.FechaEliminacion IS NULL AND p.PresupuestoId=TRY_CONVERT(BIGINT,elegido.value)
                WHERE p.PresupuestoId IS NULL OR p.ClienteId<>@Cliente)
                THROW 51601,N'[HYT_VALIDACION] Selecciona presupuestos del cliente.',1;
            INSERT INTO dbo.ComprobanteHYTPresupuesto(ComprobanteId,PresupuestoId)
            SELECT DISTINCT @Id,CONVERT(BIGINT,elegido.value) FROM OPENJSON(@Ids) AS elegido
            WHERE NOT EXISTS(SELECT 1 FROM dbo.ComprobanteHYTPresupuesto AS v WHERE v.ComprobanteId=@Id AND v.PresupuestoId=TRY_CONVERT(BIGINT,elegido.value));
            IF @@ROWCOUNT>0 UPDATE dbo.ComprobanteHYT SET ClienteId=ClienteId WHERE ComprobanteId=@Id;
        END
        ELSE
        BEGIN
            IF dbo.fn_HYTPermiso(@UsuarioId,N'COSTOS_PROVEEDOR.EDITAR')=0
                THROW 51600,N'[HYT_PERMISO] Necesita permiso de edición de costos.',1;
            IF @PresupuestoId IS NOT NULL
            BEGIN
                DECLARE @CostoPrevio BIGINT;
                SELECT @CostoPrevio=costo.CostoProveedorId FROM dbo.CostoProveedorPresupuesto AS costo WITH(UPDLOCK,HOLDLOCK)
                WHERE costo.OperacionId=@OperacionId;
                IF @CostoPrevio IS NOT NULL
                BEGIN
                    IF NOT EXISTS(SELECT 1 FROM dbo.CostoProveedorPresupuesto AS costo INNER JOIN dbo.ComprobanteHYTCosto AS v ON v.CostoProveedorId=costo.CostoProveedorId
                        WHERE costo.CostoProveedorId=@CostoPrevio AND v.ComprobanteId=@Id AND costo.PresupuestoId=@PresupuestoId
                            AND costo.Descripcion=@Descripcion AND costo.Importe=@Importe AND costo.UsuarioRegistro=@UsuarioId)
                        THROW 51601,N'[HYT_VALIDACION] La operación ya se utilizó con otros datos.',1;
                    COMMIT TRANSACTION;
                    SELECT @Id;
                    RETURN;
                END;
                IF @Importe IS NULL OR @Importe<=0 OR NULLIF(LTRIM(RTRIM(@Descripcion)),N'') IS NULL
                    OR NOT EXISTS(SELECT 1 FROM dbo.Presupuesto WITH (HOLDLOCK) WHERE PresupuestoId=@PresupuestoId AND FechaEliminacion IS NULL)
                    OR @Importe+COALESCE((SELECT SUM(costo.Importe) FROM dbo.ComprobanteHYTCosto AS v INNER JOIN dbo.CostoProveedorPresupuesto AS costo ON costo.CostoProveedorId=v.CostoProveedorId WHERE v.ComprobanteId=@Id),0)>@Total
                    THROW 51601,N'[HYT_VALIDACION] Revisa el presupuesto, la descripción y el saldo disponible para registrar el costo.',1;
                DECLARE @OperacionCosto UNIQUEIDENTIFIER=COALESCE(@OperacionId,NEWID()),@CostoId BIGINT;
                INSERT INTO dbo.CostoProveedorPresupuesto(PresupuestoId,ProveedorId,Descripcion,Importe,MonedaCodigo,DocumentoSustento,OperacionId,UsuarioRegistro)
                VALUES(@PresupuestoId,@Proveedor,@Descripcion,@Importe,@Moneda,@Documento,@OperacionCosto,@UsuarioId);
                SET @CostoId=SCOPE_IDENTITY();
                INSERT INTO dbo.ComprobanteHYTCosto(ComprobanteId,CostoProveedorId) VALUES(@Id,@CostoId);
                DECLARE @RegistroCosto NVARCHAR(50)=CONVERT(NVARCHAR(50),@CostoId);
                EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@OperacionCosto,N'CostoProveedorPresupuesto',@RegistroCosto,N'REGISTRAR';
            END
            ELSE
            BEGIN
                IF NOT EXISTS(SELECT 1 FROM OPENJSON(@Ids)) OR EXISTS(
                    SELECT 1 FROM OPENJSON(@Ids) AS elegido
                    LEFT JOIN dbo.CostoProveedorPresupuesto AS costo ON costo.CostoProveedorId=TRY_CONVERT(BIGINT,elegido.value)
                    LEFT JOIN dbo.ComprobanteHYTCosto AS v WITH(UPDLOCK,HOLDLOCK) ON v.CostoProveedorId=costo.CostoProveedorId
                    WHERE costo.CostoProveedorId IS NULL OR costo.ProveedorId<>@Proveedor OR costo.MonedaCodigo<>@Moneda OR (v.ComprobanteId IS NOT NULL AND v.ComprobanteId<>@Id))
                    THROW 51601,N'[HYT_VALIDACION] Selecciona costos disponibles del mismo proveedor y moneda.',1;
                INSERT INTO dbo.ComprobanteHYTCosto(ComprobanteId,CostoProveedorId)
                SELECT DISTINCT @Id,CONVERT(BIGINT,elegido.value) FROM OPENJSON(@Ids) AS elegido
                WHERE NOT EXISTS(SELECT 1 FROM dbo.ComprobanteHYTCosto AS v WHERE v.CostoProveedorId=TRY_CONVERT(BIGINT,elegido.value));
                IF (SELECT SUM(costo.Importe) FROM dbo.ComprobanteHYTCosto AS v INNER JOIN dbo.CostoProveedorPresupuesto AS costo ON costo.CostoProveedorId=v.CostoProveedorId WHERE v.ComprobanteId=@Id)>@Total
                    THROW 51601,N'[HYT_VALIDACION] Los costos vinculados superan el importe de la provisión.',1;
            END
        END;
        DECLARE @Registro NVARCHAR(50)=CONVERT(NVARCHAR(50),@Id),@Operacion UNIQUEIDENTIFIER=NEWID();
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@Operacion,N'ComprobanteHYT',@Registro,N'VINCULAR';
        COMMIT TRANSACTION;
        SELECT @Id;
    END TRY
    BEGIN CATCH
        IF XACT_STATE()<>0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(), @ErrorSeverity=ERROR_SEVERITY(), @ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO
GRANT EXECUTE ON OBJECT::dbo.spu_ComprobanteHYT_Vincular TO hyt_app_executor;
GO

-- Fuente: StoreProcedure/spu_CostoProveedor_Registrar.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Excluye los presupuestos eliminados.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   09/11/2026
-- Description:   Implementa spu_CostoProveedor_Registrar para Planillas.
-- =============================================
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_CostoProveedor_Registrar
    @UsuarioId NVARCHAR(128),
    @OperacionId UNIQUEIDENTIFIER,
    @PresupuestoId BIGINT,
    @ProveedorId BIGINT,
    @Descripcion NVARCHAR(300),
    @Importe DECIMAL(20,4),
    @MonedaCodigo NVARCHAR(3),
    @DocumentoSustento NVARCHAR(100) = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId, N'COSTOS_PROVEEDOR.EDITAR') = 0
           OR dbo.fn_HYTPermiso(@UsuarioId, N'PRESUPUESTOS.CONSULTAR') = 0
            THROW 51000, N'No tiene permiso para registrar costos del presupuesto.', 1;

        SET @Descripcion = TRIM(@Descripcion);
        SET @DocumentoSustento = NULLIF(TRIM(@DocumentoSustento), N'');
        IF @OperacionId IS NULL OR NULLIF(@Descripcion, N'') IS NULL
           OR @Importe IS NULL OR @Importe <= 0 OR @Importe <> ROUND(@Importe, 2)
            THROW 51000, N'Indique una descripcion y un importe positivo con hasta dos decimales.', 1;

        BEGIN TRANSACTION;

        DECLARE @CostoId BIGINT;
        SELECT @CostoId = costo.CostoProveedorId
        FROM dbo.CostoProveedorPresupuesto AS costo WITH (UPDLOCK, HOLDLOCK)
        WHERE costo.OperacionId = @OperacionId;

        IF @CostoId IS NOT NULL
        BEGIN
            IF NOT EXISTS (
                SELECT 1 FROM dbo.CostoProveedorPresupuesto AS costo
                WHERE costo.CostoProveedorId = @CostoId AND costo.UsuarioRegistro = @UsuarioId
                    AND costo.PresupuestoId = @PresupuestoId AND costo.ProveedorId = @ProveedorId
                    AND costo.Descripcion = @Descripcion AND costo.Importe = @Importe
                    AND costo.MonedaCodigo = @MonedaCodigo
                    AND costo.DocumentoSustento IS NOT DISTINCT FROM @DocumentoSustento)
                THROW 51000, N'La operacion ya se utilizo con otros datos.', 1;
        END
        ELSE
        BEGIN
            IF NOT EXISTS (SELECT 1 FROM dbo.ProveedorHYT AS proveedor WITH (HOLDLOCK)
                           WHERE proveedor.ProveedorId = @ProveedorId AND proveedor.Activo = 1)
                THROW 51000, N'Seleccione un proveedor activo.', 1;

            IF NOT EXISTS (SELECT 1 FROM dbo.Presupuesto AS p WITH (HOLDLOCK)
                           WHERE p.PresupuestoId=@PresupuestoId AND p.FechaEliminacion IS NULL)
                THROW 51000, N'Seleccione un presupuesto vigente.', 1;

            INSERT INTO dbo.CostoProveedorPresupuesto
                (PresupuestoId, ProveedorId, Descripcion, Importe, MonedaCodigo, DocumentoSustento, OperacionId, UsuarioRegistro)
            VALUES (@PresupuestoId, @ProveedorId, @Descripcion, @Importe, @MonedaCodigo,
                    @DocumentoSustento, @OperacionId, @UsuarioId);

            SET @CostoId = SCOPE_IDENTITY();
            DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @CostoId);
            EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @OperacionId, N'CostoProveedorPresupuesto', @RegistroId, N'REGISTRAR';
        END;

        COMMIT TRANSACTION;
        SELECT @CostoId AS CostoProveedorId;
    END TRY
    BEGIN CATCH
        IF XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_PlanPagoHYT_Consultar.sql
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Habilita la constancia de abono y precarga Gratificaciones con el sueldo base mensual y CTS con la mitad de ese sueldo. La precarga ordinaria excluye AFP y ONP y conserva los ajustes guardados.
-- Firma: FRANCO LARA | Create date: 09/12/2026 | Usa el sueldo total en la precarga ordinaria de planilla y conserva la base previsional.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Precarga la base semanal con la cuarta parte del sueldo mensual.
-- Firma: FRANCO LARA | Create date: 24/11/2026 | Admite evidencia de pago y periodos semestrales de CTS y Gratificaciones.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   09/11/2026
-- Description:   Consulta ajustes y datos bancarios autorizados del reporte.
-- =============================================
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   10/11/2026
-- Description:   Incluye la confirmación de pago y precarga conceptos habituales, divide la base quincenal y aplica asignación familiar y pensiones en la segunda quincena. Devuelve banco y cuenta a usuarios autorizados en el listado y muestra el CCI en abonos interbancarios.
-- =============================================
-- Firma: FRANCO LARA | Create date: 11/11/2026 | Muestra el CCI para abonos fuera de BCP y actualiza el nombre de la ficha en períodos pendientes. Devuelve el cargo actual y precarga trabajadores elegibles que aún no están en una planificación pendiente. Devuelve su inclusión y filtra los excluidos en el reporte.
-- Firma: FRANCO LARA | Create date: 30/11/2026 | Devuelve banco, cuenta y CCI separados en listados e impresiones de beneficios.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_PlanPagoHYT_Consultar
    @UsuarioId NVARCHAR(128),
    @Frecuencia VARCHAR(10),
    @Desde DATE,
    @Reporte BIT = 0
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId, N'PAGOS_PERSONAL.CONSULTAR') = 0
            THROW 51000, N'No tiene permiso para consultar la planificacion.', 1;

        IF @Frecuencia IS NULL OR @Frecuencia NOT IN ('SEMANAL', 'QUINCENAL', 'MENSUAL', 'CTS', 'GRATIF')
           OR @Desde IS NULL OR @Desde > '99991224'
           OR (@Frecuencia = 'SEMANAL' AND DATEDIFF(DAY, '19000101', @Desde) % 7 <> 0)
           OR (@Frecuencia = 'QUINCENAL' AND DAY(@Desde) NOT IN (1,16))
           OR (@Frecuencia = 'MENSUAL' AND DAY(@Desde) <> 1)
           OR (@Frecuencia = 'CTS' AND (DAY(@Desde) <> 1 OR MONTH(@Desde) NOT IN (5,11) OR @Desde >= '99991101'))
           OR (@Frecuencia = 'GRATIF' AND (DAY(@Desde) <> 1 OR MONTH(@Desde) NOT IN (1,7)))
            THROW 51000, N'Seleccione el inicio valido del periodo.', 1;

        DECLARE @Hasta DATE = CASE WHEN @Frecuencia = 'SEMANAL' THEN DATEADD(DAY, 6, @Desde)
            WHEN @Frecuencia = 'QUINCENAL' AND DAY(@Desde) = 1 THEN DATEADD(DAY, 14, @Desde)
            WHEN @Frecuencia IN ('CTS','GRATIF') THEN EOMONTH(@Desde, 5)
            ELSE EOMONTH(@Desde) END;
        DECLARE @Beneficio BIT = CASE WHEN @Frecuencia IN ('CTS','GRATIF') THEN 1 ELSE 0 END;

        DECLARE @Quincena TINYINT=CASE WHEN @Frecuencia='QUINCENAL' THEN CASE DAY(@Desde) WHEN 1 THEN 1 ELSE 2 END END;
        DECLARE @PlanId BIGINT, @NumeroPlan BIGINT, @Version BINARY(8), @FechaPago DATE, @ReferenciaPago NVARCHAR(100),
                @ObservacionPago NVARCHAR(1000), @AdjuntosPago NVARCHAR(MAX);
        SELECT @PlanId = periodo.PlanId, @NumeroPlan = periodo.NumeroPlan, @Version = periodo.VersionFila,
               @FechaPago = periodo.FechaPago, @ReferenciaPago = periodo.ReferenciaPago,
               @ObservacionPago = periodo.ObservacionPago, @AdjuntosPago = periodo.AdjuntosPago
        FROM dbo.PlanPagoHYT AS periodo WHERE periodo.Frecuencia = @Frecuencia AND periodo.Desde = @Desde;

        DECLARE @VerCuenta BIT = CASE WHEN dbo.fn_HYTPermiso(@UsuarioId, N'TRABAJADORES.CUENTA') = 1 THEN 1 ELSE 0 END;
        DECLARE @Filas TABLE (TrabajadorId BIGINT PRIMARY KEY, Nombre NVARCHAR(180), Cargo NVARCHAR(100),
            Tipo VARCHAR(10), Base DECIMAL(18,2), MinutosExtra INT, ImporteExtra DECIMAL(18,2), Descuento DECIMAL(18,2),
            Ajustes NVARCHAR(MAX), SueldoMensual DECIMAL(18,2), Banco NVARCHAR(80), Cuenta NVARCHAR(34), Cci NVARCHAR(34), CuentaCts VARCHAR(34),
            Incluido BIT NOT NULL DEFAULT (1));
        DECLARE @PorIncorporar BIT = 0;
        IF @PlanId IS NOT NULL
        BEGIN
            INSERT INTO @Filas (TrabajadorId, Nombre, Cargo, Tipo, Base, MinutosExtra, ImporteExtra, Descuento,
                Ajustes, SueldoMensual, Banco, Cuenta, Cci, Incluido, CuentaCts)
                SELECT detalle.TrabajadorId,
                       CASE WHEN @FechaPago IS NULL AND trabajador.Nombres IS NOT NULL
                           THEN trabajador.NombreCompleto ELSE detalle.Nombre END AS Nombre,
                       cargo.Nombre AS Cargo, detalle.Tipo, detalle.Base,
                       detalle.MinutosExtra, detalle.ImporteExtra, detalle.Descuento,
                       detalle.Ajustes,
                       CASE WHEN @Quincena=2 THEN COALESCE(trabajador.SueldoMensual,0) END AS SueldoMensual,
                       CASE WHEN @VerCuenta = 1 THEN trabajador.Banco END AS Banco,
                       CASE WHEN @VerCuenta = 1 THEN CASE
                           WHEN @Reporte=0 AND trabajador.CuentaInterbancaria IS NOT NULL
                        AND TRIM(trabajador.Banco) COLLATE Latin1_General_100_CI_AI NOT IN
                            (N'BCP',N'Banco de Crédito',N'Banco de Crédito del Perú',N'Banco de Crédito del Perú (BCP)') THEN trabajador.CuentaInterbancaria
                           ELSE trabajador.NumeroCuenta END END AS Cuenta,
                       CASE WHEN @VerCuenta = 1 AND @Reporte = 1 THEN trabajador.CuentaInterbancaria END AS Cci, detalle.Incluido,
                       CASE WHEN @VerCuenta=1 AND @Frecuencia='CTS' THEN CASE WHEN @FechaPago IS NULL THEN trabajador.CuentaCts ELSE detalle.CuentaCts END END
                FROM dbo.PlanPagoDetalleHYT AS detalle
                INNER JOIN dbo.TrabajadorHYT AS trabajador ON trabajador.TrabajadorId = detalle.TrabajadorId
                LEFT JOIN dbo.CargoTrabajadorHYT AS cargo ON cargo.CargoId = trabajador.CargoId
                WHERE detalle.PlanId = @PlanId AND (@Reporte = 0 OR detalle.Incluido = 1);
        END;

        IF @FechaPago IS NULL AND (@PlanId IS NULL OR @Reporte=0)
        BEGIN
            DECLARE @Trabajadores TABLE (TrabajadorId BIGINT PRIMARY KEY, Nombre NVARCHAR(180), Cargo NVARCHAR(100), Tipo VARCHAR(10),
                Sueldo DECIMAL(18,2), Base DECIMAL(18,2),
                Banco NVARCHAR(80), Cuenta NVARCHAR(34));
            INSERT INTO @Trabajadores(TrabajadorId,Nombre,Cargo,Tipo,Sueldo,Base,Banco,Cuenta)
            SELECT trabajador.TrabajadorId,trabajador.NombreCompleto,cargo.Nombre,trabajador.Tipo,sueldo.Mensual,
                CASE WHEN @Frecuencia='GRATIF' THEN sueldo.Mensual
                    WHEN @Frecuencia='CTS' THEN ROUND(sueldo.Mensual/2,2)
                    WHEN @Frecuencia='SEMANAL' THEN ROUND(pago.Mensual/4,2)
                    WHEN @Quincena=1 THEN ROUND(pago.Mensual/2,2)
                    WHEN @Quincena=2 THEN pago.Mensual-ROUND(pago.Mensual/2,2) ELSE pago.Mensual END,
                CASE WHEN @VerCuenta=1 THEN trabajador.Banco END,
                CASE WHEN @VerCuenta=1 THEN CASE
                    WHEN @Reporte=0 AND trabajador.CuentaInterbancaria IS NOT NULL
                        AND TRIM(trabajador.Banco) COLLATE Latin1_General_100_CI_AI NOT IN
                            (N'BCP',N'Banco de Crédito',N'Banco de Crédito del Perú',N'Banco de Crédito del Perú (BCP)') THEN trabajador.CuentaInterbancaria
                    ELSE trabajador.NumeroCuenta END END
            FROM dbo.TrabajadorHYT AS trabajador
            LEFT JOIN dbo.CargoTrabajadorHYT AS cargo ON cargo.CargoId = trabajador.CargoId
            CROSS APPLY (VALUES(COALESCE(trabajador.SueldoMensual,0))) AS sueldo(Mensual)
            CROSS APPLY (VALUES(COALESCE(CASE WHEN @Beneficio=0 AND trabajador.Tipo='PLANILLA'
                THEN trabajador.SueldoTotalMensual END,sueldo.Mensual))) AS pago(Mensual)
            WHERE ((@Beneficio=0 AND trabajador.Activo=1 AND trabajador.FrecuenciaPago=@Frecuencia AND trabajador.FechaIngreso<=@Hasta) OR (@Beneficio=1 AND trabajador.Tipo='PLANILLA' AND
            (trabajador.FechaIngreso<=@Hasta OR EXISTS (
                SELECT 1 FROM dbo.CeseTrabajadorHYT AS cese
                WHERE cese.TrabajadorId=trabajador.TrabajadorId AND cese.UltimoDiaTrabajado>=@Hasta
                  AND cese.FechaReingreso<=trabajador.FechaIngreso))
            AND (trabajador.Activo=1 OR EXISTS (
                SELECT 1 FROM dbo.CeseTrabajadorHYT AS cese
                WHERE cese.TrabajadorId=trabajador.TrabajadorId AND cese.UltimoDiaTrabajado>=@Hasta))
            AND NOT EXISTS (
                SELECT 1 FROM dbo.CeseTrabajadorHYT AS cese
                WHERE cese.TrabajadorId=trabajador.TrabajadorId AND cese.UltimoDiaTrabajado<@Hasta
                  AND (cese.FechaReingreso IS NULL OR cese.FechaReingreso>@Hasta))))
                AND NOT EXISTS (SELECT 1 FROM @Filas AS guardado WHERE guardado.TrabajadorId=trabajador.TrabajadorId);
            IF @PlanId IS NOT NULL AND @@ROWCOUNT > 0 SET @PorIncorporar = 1;

            DECLARE @Precarga TABLE (TrabajadorId BIGINT, ConceptoId BIGINT, Nombre NVARCHAR(100),
                Tipo VARCHAR(10), Porcentaje DECIMAL(7,4), Importe DECIMAL(18,2), BasePorcentaje DECIMAL(18,2));
            INSERT INTO @Precarga(TrabajadorId,ConceptoId,Nombre,Tipo,Porcentaje,Importe,BasePorcentaje)
            SELECT personal.TrabajadorId,concepto.ConceptoId,concepto.Nombre,
                CASE WHEN concepto.Naturaleza='ABONO' THEN 'ABONO' ELSE 'DESCUENTO' END,
                CASE WHEN concepto.Calculo='PORCENTAJE' THEN concepto.Valor END,
                CASE WHEN concepto.Calculo='PORCENTAJE' THEN
                    ROUND(COALESCE(calculo.BaseMensual,personal.Base)*COALESCE(concepto.Valor,0)/100,2)
                    ELSE COALESCE(concepto.Valor,0) END,
                calculo.BaseMensual
            FROM @Trabajadores AS personal
            CROSS JOIN dbo.ConceptoPlanillaHYT AS concepto
            CROSS APPLY (VALUES(CASE WHEN concepto.Calculo='PORCENTAJE' AND @Quincena=2
                    AND concepto.CodigoSistema='ASIGNACION_FAMILIAR' THEN personal.Sueldo END)) AS calculo(BaseMensual)
            WHERE @Beneficio=0 AND concepto.Activo=1 AND concepto.Regimen IS NULL
                AND (ISNULL(@Quincena,0)<>1 OR concepto.CodigoSistema IS NULL)
                AND EXISTS (SELECT 1 FROM dbo.TrabajadorConceptoHYT AS asignado
                    WHERE asignado.TrabajadorId=personal.TrabajadorId AND asignado.ConceptoId=concepto.ConceptoId);

            INSERT INTO @Filas (TrabajadorId, Nombre, Cargo, Tipo, Base, MinutosExtra, Banco, Cuenta,
                SueldoMensual, ImporteExtra, Descuento, Ajustes)
                SELECT personal.TrabajadorId, personal.Nombre, personal.Cargo, personal.Tipo, personal.Base, 0 AS MinutosExtra,
                       personal.Banco,personal.Cuenta,
                       CASE WHEN @Quincena=2 THEN personal.Sueldo END AS SueldoMensual,
                       COALESCE(totales.Abonos,0) AS ImporteExtra, COALESCE(totales.Cargos,0) AS Descuento,
                       JSON_QUERY((SELECT ajuste.Tipo,@Desde AS Fecha,ajuste.Nombre AS Concepto,
                           0 AS Horas,ajuste.Importe,ajuste.ConceptoId,ajuste.Porcentaje,ajuste.BasePorcentaje
                           FROM @Precarga AS ajuste WHERE ajuste.TrabajadorId=personal.TrabajadorId
                           ORDER BY ajuste.Tipo,ajuste.Nombre FOR JSON PATH)) AS Ajustes
                FROM @Trabajadores AS personal
                OUTER APPLY (
                    SELECT SUM(CASE WHEN ajuste.Tipo='ABONO' THEN ajuste.Importe ELSE 0 END) AS Abonos,
                           SUM(CASE WHEN ajuste.Tipo='DESCUENTO' THEN ajuste.Importe ELSE 0 END) AS Cargos
                    FROM @Precarga AS ajuste WHERE ajuste.TrabajadorId=personal.TrabajadorId
                ) AS totales;
        END;

        SELECT (SELECT @PlanId AS PlanId, @NumeroPlan AS NumeroPlan, @Version AS VersionFila, @Frecuencia AS Frecuencia,
            @Desde AS Desde, @Hasta AS Hasta, @VerCuenta AS VerCuenta,
            @FechaPago AS FechaPago, @ReferenciaPago AS ReferenciaPago, @PorIncorporar AS PorIncorporar,
            @ObservacionPago AS ObservacionPago, JSON_QUERY(@AdjuntosPago) AS AdjuntosPago,
            JSON_QUERY(COALESCE((SELECT fila.TrabajadorId, fila.Nombre, fila.Cargo, fila.Tipo, fila.Base, fila.MinutosExtra,
                fila.ImporteExtra, fila.Descuento, JSON_QUERY(fila.Ajustes) AS Ajustes, fila.SueldoMensual,
                CASE WHEN fila.Tipo='PLANILLA' AND trabajador.SueldoTotalMensual IS NOT NULL
                    THEN CASE @Frecuencia WHEN 'SEMANAL' THEN ROUND(COALESCE(trabajador.SueldoMensual,0)/4,2)
                        WHEN 'MENSUAL' THEN COALESCE(trabajador.SueldoMensual,0) END END AS BasePrevisional,
                CASE WHEN @VerCuenta=1 THEN CASE @Frecuencia
                    WHEN 'CTS' THEN CASE WHEN @FechaPago IS NULL THEN trabajador.BancoCts ELSE destino.BancoCts END
                    WHEN 'GRATIF' THEN trabajador.Banco ELSE fila.Banco END END AS Banco,
                CASE WHEN @VerCuenta=1 THEN CASE @Frecuencia
                    WHEN 'CTS' THEN CASE WHEN @FechaPago IS NULL THEN trabajador.CuentaCts ELSE fila.CuentaCts END
                    WHEN 'GRATIF' THEN trabajador.NumeroCuenta ELSE fila.Cuenta END END AS Cuenta,
                CASE WHEN @VerCuenta=1 THEN CASE @Frecuencia
                    WHEN 'CTS' THEN CASE WHEN @FechaPago IS NULL THEN trabajador.CciCts ELSE destino.CciCts END
                    WHEN 'GRATIF' THEN trabajador.CuentaInterbancaria ELSE fila.Cci END END AS Cci,
                fila.Incluido,
                CONVERT(BIT, CASE WHEN @Beneficio=0 AND @FechaPago IS NOT NULL AND fila.Incluido=1
                    AND EXISTS (SELECT 1 FROM dbo.MovimientoPersonalHYT AS pago
                        WHERE pago.TrabajadorId=fila.TrabajadorId AND pago.Concepto='PAGO'
                            AND pago.Descripcion=CONCAT(N'Planificacion de Planilla #', @PlanId)
                            AND pago.Frecuencia=@Frecuencia AND pago.PeriodoDesde=@Desde AND pago.PeriodoHasta=@Hasta)
                    THEN 1 ELSE 0 END) AS PuedeImprimirConstancia,
                CASE WHEN @VerCuenta=1 AND @Frecuencia='CTS'
                    THEN CASE WHEN @FechaPago IS NULL THEN trabajador.CuentaCts ELSE fila.CuentaCts END END AS CuentaCts,
                CASE WHEN @Beneficio=1 AND trabajador.FechaIngreso<=@Hasta THEN trabajador.FechaIngreso END AS FechaIngreso
                FROM @Filas AS fila
                INNER JOIN dbo.TrabajadorHYT AS trabajador ON trabajador.TrabajadorId=fila.TrabajadorId
                LEFT JOIN dbo.PlanPagoDetalleHYT AS destino ON destino.PlanId=@PlanId AND destino.TrabajadorId=fila.TrabajadorId
                    AND @Frecuencia='CTS' AND @FechaPago IS NOT NULL AND @VerCuenta=1
                ORDER BY fila.Tipo, fila.Nombre, fila.TrabajadorId FOR JSON PATH), N'[]')) AS Filas,
            JSON_QUERY(CASE WHEN @Reporte=0 AND @FechaPago IS NULL THEN (
                SELECT concepto.ConceptoId,concepto.Nombre,concepto.Naturaleza,concepto.Calculo,concepto.Valor,
                    CONVERT(BIT,CASE WHEN @Quincena=2 AND (concepto.Regimen IS NOT NULL OR concepto.CodigoSistema='ASIGNACION_FAMILIAR')
                        THEN 1 ELSE 0 END) AS BaseMensual,
                    CONVERT(BIT,CASE WHEN concepto.Regimen IS NOT NULL THEN 1 ELSE 0 END) AS Previsional
                FROM dbo.ConceptoPlanillaHYT AS concepto WHERE @Beneficio=0 AND concepto.Activo=1
                    AND (ISNULL(@Quincena,0)<>1 OR (concepto.Regimen IS NULL AND concepto.CodigoSistema IS NULL))
                ORDER BY concepto.Nombre FOR JSON PATH) END) AS Conceptos
            FOR JSON PATH, WITHOUT_ARRAY_WRAPPER) AS Datos;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_PlanPagoHYT_Guardar.sql
-- Firma: FRANCO LARA | Create date: 17/12/2026 | Excluye los presupuestos eliminados.
-- Firma: FRANCO LARA | Create date: 09/12/2026 | Permite conservar la base del sueldo original para ajustes previsionales semanales y mensuales.
-- Firma: FRANCO LARA | Create date: 24/11/2026 | Guarda importes de CTS y Gratificaciones; la cuenta CTS se administra en el maestro y el correlativo se asigna por serie.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   09/11/2026
-- Description:   Guarda ajustes detallados y calcula los acumulados.
-- =============================================
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   10/11/2026
-- Description:   Bloquea la edición tras confirmar el pago y guarda abonos y cargos por concepto y conserva la base mensual de porcentajes quincenales cuando corresponde.
-- =============================================
-- Firma: FRANCO LARA | Create date: 11/11/2026 | Incorpora trabajadores elegibles sin eliminar los ya guardados y persiste su selección para el pago.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_PlanPagoHYT_Guardar
    @UsuarioId NVARCHAR(128),
    @Frecuencia VARCHAR(10),
    @Desde DATE,
    @VersionFila BINARY(8),
    @Filas NVARCHAR(MAX)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId, N'PAGOS_PERSONAL.EDITAR') = 0
            THROW 51000, N'No tiene permiso para guardar la planificacion.', 1;

        IF @Frecuencia IS NULL OR @Frecuencia NOT IN ('SEMANAL', 'QUINCENAL', 'MENSUAL', 'CTS', 'GRATIF')
           OR @Desde IS NULL OR @Desde > '99991224'
           OR (@Frecuencia = 'SEMANAL' AND DATEDIFF(DAY, '19000101', @Desde) % 7 <> 0)
           OR (@Frecuencia = 'QUINCENAL' AND DAY(@Desde) NOT IN (1,16))
           OR (@Frecuencia = 'MENSUAL' AND DAY(@Desde) <> 1)
           OR (@Frecuencia = 'CTS' AND (DAY(@Desde) <> 1 OR MONTH(@Desde) NOT IN (5,11) OR @Desde >= '99991101'))
           OR (@Frecuencia = 'GRATIF' AND (DAY(@Desde) <> 1 OR MONTH(@Desde) NOT IN (1,7)))
            THROW 51000, N'Seleccione el inicio valido del periodo.', 1;

        DECLARE @Hasta DATE = CASE WHEN @Frecuencia = 'SEMANAL' THEN DATEADD(DAY, 6, @Desde)
            WHEN @Frecuencia = 'QUINCENAL' AND DAY(@Desde) = 1 THEN DATEADD(DAY, 14, @Desde)
            WHEN @Frecuencia IN ('CTS','GRATIF') THEN EOMONTH(@Desde, 5)
            ELSE EOMONTH(@Desde) END;
        DECLARE @Beneficio BIT = CASE WHEN @Frecuencia IN ('CTS','GRATIF') THEN 1 ELSE 0 END;

        IF COALESCE(ISJSON(@Filas, ARRAY), 0) <> 1
            THROW 51000, N'La planificacion no es valida.', 1;

        DECLARE @Datos TABLE (TrabajadorId BIGINT PRIMARY KEY, Base DECIMAL(20,4), MinutosExtra INT,
                              ImporteExtra DECIMAL(20,4), Descuento DECIMAL(20,4), Ajustes NVARCHAR(MAX), Incluido BIT NOT NULL);
        INSERT INTO @Datos (TrabajadorId, Base, MinutosExtra, ImporteExtra, Descuento, Ajustes, Incluido)
        SELECT fila.TrabajadorId, fila.Base, fila.MinutosExtra, fila.ImporteExtra, fila.Descuento, fila.Ajustes,
            COALESCE(fila.Incluido, 1)
        FROM OPENJSON(@Filas) WITH (TrabajadorId BIGINT, Base DECIMAL(20,4), MinutosExtra INT,
            ImporteExtra DECIMAL(20,4), Descuento DECIMAL(20,4), Ajustes NVARCHAR(MAX) AS JSON, Incluido BIT) AS fila;
        IF EXISTS (SELECT 1 FROM @Datos AS fila WHERE fila.Ajustes IS NOT NULL AND ISJSON(fila.Ajustes, ARRAY) <> 1)
            THROW 51000, N'Los ajustes del periodo no son validos.', 1;

        IF @Beneficio=1 AND EXISTS (SELECT 1 FROM @Datos AS fila
            WHERE fila.MinutosExtra<>0 OR fila.ImporteExtra<>0 OR fila.Descuento<>0
                OR EXISTS (SELECT 1 FROM OPENJSON(fila.Ajustes)))
            THROW 51000, N'Ingrese el importe final del beneficio por trabajador.', 1;

        DECLARE @Ajustes TABLE (Orden INT IDENTITY(1,1), TrabajadorId BIGINT, Tipo VARCHAR(10), Fecha DATE, Presupuesto NVARCHAR(40),
            Concepto NVARCHAR(300), Horas INT, Importe DECIMAL(20,4), ConceptoId BIGINT, Porcentaje DECIMAL(7,4), BasePorcentaje DECIMAL(18,2));
        INSERT INTO @Ajustes (TrabajadorId, Tipo, Fecha, Presupuesto, Concepto, Horas, Importe, ConceptoId, Porcentaje, BasePorcentaje)
        SELECT fila.TrabajadorId, ajuste.Tipo, ajuste.Fecha, NULLIF(TRIM(ajuste.Presupuesto), N''),
               COALESCE(NULLIF(TRIM(ajuste.Concepto), N''), concepto.Nombre), ajuste.Horas, ajuste.Importe,
               ajuste.ConceptoId, ajuste.Porcentaje, ajuste.BasePorcentaje
        FROM @Datos AS fila CROSS APPLY OPENJSON(fila.Ajustes)
        WITH (Tipo VARCHAR(10), Fecha DATE, Presupuesto NVARCHAR(40), Concepto NVARCHAR(300),
              Horas INT, Importe DECIMAL(20,4), ConceptoId BIGINT, Porcentaje DECIMAL(7,4), BasePorcentaje DECIMAL(18,2)) AS ajuste
        LEFT JOIN dbo.ConceptoPlanillaHYT AS concepto ON concepto.ConceptoId=ajuste.ConceptoId;

        UPDATE ajuste SET Importe=ROUND(COALESCE(ajuste.BasePorcentaje,fila.Base)*ajuste.Porcentaje/100,2)
        FROM @Ajustes AS ajuste INNER JOIN @Datos AS fila ON fila.TrabajadorId=ajuste.TrabajadorId
        WHERE ajuste.Porcentaje BETWEEN 0 AND 100 AND ajuste.ConceptoId IS NOT NULL;

        IF EXISTS (
            SELECT 1 FROM @Ajustes AS ajuste
            WHERE ajuste.Tipo IS NULL OR ajuste.Tipo NOT IN ('EXTRA', 'ABONO', 'DESCUENTO')
               OR ajuste.Fecha IS NULL OR ajuste.Fecha NOT BETWEEN @Desde AND @Hasta
               OR ajuste.Horas IS NULL OR (ajuste.Tipo = 'EXTRA' AND ajuste.Horas NOT BETWEEN 1 AND 24)
               OR (ajuste.Tipo IN ('ABONO','DESCUENTO') AND (ajuste.Horas<>0 OR ajuste.Concepto IS NULL))
               OR (ajuste.Tipo='ABONO' AND ajuste.ConceptoId IS NULL)
               OR (ajuste.Tipo='EXTRA' AND ajuste.ConceptoId IS NOT NULL)
               OR (ajuste.Porcentaje IS NOT NULL AND (ajuste.ConceptoId IS NULL OR ajuste.Porcentaje NOT BETWEEN 0 AND 100))
               OR (ajuste.BasePorcentaje IS NOT NULL AND (ajuste.BasePorcentaje<0 OR ajuste.ConceptoId IS NULL
                   OR (NOT (@Frecuencia='QUINCENAL' AND DAY(@Desde)=16)
                       AND NOT (@Frecuencia IN ('SEMANAL','MENSUAL') AND EXISTS (
                           SELECT 1 FROM dbo.ConceptoPlanillaHYT AS previsional
                           WHERE previsional.ConceptoId=ajuste.ConceptoId AND previsional.Regimen IS NOT NULL)))))
               OR (ajuste.ConceptoId IS NOT NULL AND NOT EXISTS (
                   SELECT 1 FROM dbo.ConceptoPlanillaHYT AS concepto WHERE concepto.ConceptoId=ajuste.ConceptoId))
               OR (ajuste.Presupuesto IS NULL AND ajuste.Concepto IS NULL)
               OR ajuste.Importe IS NULL OR ajuste.Importe < 0 OR ajuste.Importe <> ROUND(ajuste.Importe, 2)
               OR (ajuste.Tipo = 'DESCUENTO' AND ajuste.Importe = 0 AND ajuste.ConceptoId IS NULL)
               OR (ajuste.Presupuesto IS NOT NULL AND NOT EXISTS (
                   SELECT 1 FROM dbo.Presupuesto AS presupuesto
                   WHERE presupuesto.FechaEliminacion IS NULL AND (presupuesto.NumeroPresupuesto = ajuste.Presupuesto OR presupuesto.NumeroInterno = ajuste.Presupuesto))))
            THROW 51000, N'Revise fecha, presupuesto, concepto, horas e importe de los ajustes.', 1;

        UPDATE fila SET MinutosExtra = COALESCE(totales.Horas, 0) * 60,
            ImporteExtra = COALESCE(totales.Extra, 0), Descuento = COALESCE(totales.Descuento, 0),
            Ajustes = COALESCE((SELECT ajuste.Tipo,ajuste.Fecha,ajuste.Presupuesto,ajuste.Concepto,
                ajuste.Horas,ajuste.Importe,ajuste.ConceptoId,ajuste.Porcentaje,ajuste.BasePorcentaje
                FROM @Ajustes AS ajuste WHERE ajuste.TrabajadorId=fila.TrabajadorId ORDER BY ajuste.Orden FOR JSON PATH),N'[]')
        FROM @Datos AS fila
        OUTER APPLY (
            SELECT SUM(CASE WHEN ajuste.Tipo = 'EXTRA' THEN ajuste.Horas ELSE 0 END) AS Horas,
                   SUM(CASE WHEN ajuste.Tipo IN ('EXTRA','ABONO') THEN ajuste.Importe ELSE 0 END) AS Extra,
                   SUM(CASE WHEN ajuste.Tipo = 'DESCUENTO' THEN ajuste.Importe ELSE 0 END) AS Descuento
            FROM @Ajustes AS ajuste WHERE ajuste.TrabajadorId = fila.TrabajadorId
        ) AS totales
        WHERE fila.Ajustes IS NOT NULL;

        IF NOT EXISTS (SELECT 1 FROM @Datos) OR EXISTS (
            SELECT 1 FROM @Datos AS fila
            WHERE fila.Base IS NULL OR fila.ImporteExtra IS NULL OR fila.Descuento IS NULL OR fila.MinutosExtra IS NULL
               OR fila.Base < 0 OR fila.ImporteExtra < 0 OR fila.Descuento < 0 OR fila.MinutosExtra < 0
               OR fila.Descuento > fila.Base + fila.ImporteExtra
               OR fila.Base <> ROUND(fila.Base, 2) OR fila.ImporteExtra <> ROUND(fila.ImporteExtra, 2)
               OR fila.Descuento <> ROUND(fila.Descuento, 2))
            THROW 51000, N'Revise los importes y minutos de la planificacion.', 1;

        BEGIN TRANSACTION;
        DECLARE @Serie VARCHAR(10) = CASE WHEN @Frecuencia IN ('CTS','GRATIF') THEN @Frecuencia ELSE 'PLANILLA' END;
        DECLARE @Recurso NVARCHAR(255) = CONCAT(N'HYT:PlanPago:Correlativo:', @Serie);
        DECLARE @Bloqueo INT;
        EXEC @Bloqueo=sys.sp_getapplock @Resource=@Recurso,@LockMode=N'Exclusive',@LockOwner=N'Transaction',@LockTimeout=10000;
        IF @Bloqueo<0
            THROW 51000,N'No se pudo reservar el correlativo de la planificacion. Reintente.',1;
        DECLARE @PlanId BIGINT, @Actual BINARY(8), @FechaPago DATE;
        SELECT @PlanId = periodo.PlanId, @Actual = periodo.VersionFila, @FechaPago = periodo.FechaPago
        FROM dbo.PlanPagoHYT AS periodo WITH (UPDLOCK, HOLDLOCK)
        WHERE periodo.Frecuencia = @Frecuencia AND periodo.Desde = @Desde;
        IF @FechaPago IS NOT NULL
            THROW 51000, N'La planificacion ya esta pagada y cerrada.', 1;
        IF @Actual IS DISTINCT FROM @VersionFila
            THROW 51000, N'La planificacion cambio. Vuelva a abrirla.', 1;

        IF EXISTS (
            SELECT 1 FROM @Ajustes AS ajuste
            INNER JOIN dbo.ConceptoPlanillaHYT AS concepto WITH (HOLDLOCK) ON concepto.ConceptoId=ajuste.ConceptoId
            WHERE (concepto.Activo=0 OR ajuste.Tipo<>CASE WHEN concepto.Naturaleza='ABONO' THEN 'ABONO' ELSE 'DESCUENTO' END)
                AND NOT EXISTS (
                    SELECT 1 FROM dbo.PlanPagoDetalleHYT AS detalle
                    CROSS APPLY OPENJSON(detalle.Ajustes) WITH (ConceptoId BIGINT,Tipo VARCHAR(10)) AS guardado
                    WHERE detalle.PlanId=@PlanId AND detalle.TrabajadorId=ajuste.TrabajadorId
                        AND guardado.ConceptoId=ajuste.ConceptoId AND guardado.Tipo=ajuste.Tipo))
            THROW 51000,N'Un concepto ya no está disponible para ese tipo de ajuste.',1;

        IF EXISTS (
            SELECT detalle.TrabajadorId FROM dbo.PlanPagoDetalleHYT AS detalle WHERE detalle.PlanId = @PlanId
            EXCEPT SELECT fila.TrabajadorId FROM @Datos AS fila)
            THROW 51000, N'El detalle no coincide con la planificacion guardada.', 1;

        IF EXISTS (
            SELECT 1 FROM @Datos AS fila
            LEFT JOIN dbo.TrabajadorHYT AS trabajador WITH (HOLDLOCK) ON trabajador.TrabajadorId = fila.TrabajadorId
            LEFT JOIN dbo.PlanPagoDetalleHYT AS detalle ON detalle.PlanId = @PlanId AND detalle.TrabajadorId = fila.TrabajadorId
            WHERE (detalle.TrabajadorId IS NULL OR (@Beneficio=1 AND fila.Incluido=1))
                AND (trabajador.TrabajadorId IS NULL OR NOT ((@Beneficio=0 AND trabajador.Activo=1 AND trabajador.FrecuenciaPago=@Frecuencia AND trabajador.FechaIngreso<=@Hasta) OR (@Beneficio=1 AND trabajador.Tipo='PLANILLA' AND
            (trabajador.FechaIngreso<=@Hasta OR EXISTS (
                SELECT 1 FROM dbo.CeseTrabajadorHYT AS cese
                WHERE cese.TrabajadorId=trabajador.TrabajadorId AND cese.UltimoDiaTrabajado>=@Hasta
                  AND cese.FechaReingreso<=trabajador.FechaIngreso))
            AND (trabajador.Activo=1 OR EXISTS (
                SELECT 1 FROM dbo.CeseTrabajadorHYT AS cese
                WHERE cese.TrabajadorId=trabajador.TrabajadorId AND cese.UltimoDiaTrabajado>=@Hasta))
            AND NOT EXISTS (
                SELECT 1 FROM dbo.CeseTrabajadorHYT AS cese
                WHERE cese.TrabajadorId=trabajador.TrabajadorId AND cese.UltimoDiaTrabajado<@Hasta
                  AND (cese.FechaReingreso IS NULL OR cese.FechaReingreso>@Hasta))))))
            THROW 51000, N'El personal del periodo cambio. Vuelva a consultarlo.', 1;

        IF @PlanId IS NULL
        BEGIN
            DECLARE @Numero BIGINT;
            SELECT @Numero=COALESCE(MAX(periodo.NumeroPlan),0)+1 FROM dbo.PlanPagoHYT AS periodo WHERE periodo.SeriePlan=@Serie;
            INSERT INTO dbo.PlanPagoHYT (Frecuencia, Desde, Hasta, SeriePlan, NumeroPlan)
            VALUES (@Frecuencia, @Desde, @Hasta, @Serie, @Numero);
            SET @PlanId = SCOPE_IDENTITY();
        END
        ELSE
        BEGIN
            UPDATE detalle SET Base = fila.Base, MinutosExtra = fila.MinutosExtra,
                ImporteExtra = fila.ImporteExtra, Descuento = fila.Descuento, Ajustes = fila.Ajustes, Incluido = fila.Incluido
            FROM dbo.PlanPagoDetalleHYT AS detalle INNER JOIN @Datos AS fila ON fila.TrabajadorId = detalle.TrabajadorId
            WHERE detalle.PlanId = @PlanId;
            UPDATE dbo.PlanPagoHYT SET Hasta = @Hasta WHERE PlanId = @PlanId;
        END;

        INSERT INTO dbo.PlanPagoDetalleHYT (PlanId, TrabajadorId, Nombre, Tipo, Base, MinutosExtra, ImporteExtra, Descuento, Ajustes, Incluido)
        SELECT @PlanId, fila.TrabajadorId, trabajador.NombreCompleto, trabajador.Tipo,
               fila.Base, fila.MinutosExtra, fila.ImporteExtra, fila.Descuento, fila.Ajustes, fila.Incluido
        FROM @Datos AS fila INNER JOIN dbo.TrabajadorHYT AS trabajador ON trabajador.TrabajadorId = fila.TrabajadorId
        WHERE NOT EXISTS (SELECT 1 FROM dbo.PlanPagoDetalleHYT AS detalle
            WHERE detalle.PlanId = @PlanId AND detalle.TrabajadorId = fila.TrabajadorId);

        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @PlanId);
        DECLARE @CorrelacionId UNIQUEIDENTIFIER = NEWID();
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'PlanPagoHYT', @RegistroId, N'GUARDAR';
        COMMIT TRANSACTION;
        SELECT @PlanId AS PlanId;
    END TRY
    BEGIN CATCH
        IF XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_MantTienda_Listar.sql
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Lista Tienda, búsqueda SQL y página fija de veinte.
-- =============================================
-- Firma: FRANCO LARA | Create date: 05/11/2026 | Listado y búsqueda por código/nombre del cliente, con veinte filas por página.
-- Firma: FRANCO LARA | Create date: 04/12/2026 | Devuelve el centro SAP FICO y permite buscar tiendas por ese código.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_MantTienda_Listar
    @UsuarioId NVARCHAR(128), @Pagina INT = 1, @Busqueda NVARCHAR(200) = NULL,
    @PadreId BIGINT = NULL, @SoloActivos BIT = 0
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF NOT EXISTS
        (
            SELECT 1 FROM dbo.AspNetUsers AS usuario
            INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId = usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId = rol.RoleId
            WHERE usuario.Id = @UsuarioId AND usuario.Activo = 1 AND permiso.CodigoPermiso = N'TIENDAS.CONSULTAR'
        ) THROW 51200, N'[HYT_PERMISO] No tiene permiso para esta operación.', 1;
        IF @Pagina < 1 OR @Pagina > 100000000 THROW 51201, N'[HYT_VALIDACION] Página no válida.', 1;
        DECLARE @Patron NVARCHAR(410) = NULL;
        SET @Busqueda = NULLIF(LTRIM(RTRIM(@Busqueda)), N'');
        IF @Busqueda IS NOT NULL SET @Patron = N'%' + REPLACE(REPLACE(REPLACE(REPLACE(@Busqueda,N'~',N'~~'),N'%',N'~%'),N'_',N'~_'),N'[',N'~[') + N'%';
        SELECT m.TiendaId AS Id, m.Codigo AS Codigo, m.Nombre AS Descripcion, CASE WHEN m.Activo = 1 THEN N'ACTIVO' ELSE N'INACTIVO' END AS Estado,
            CONCAT_WS(N' / ',NULLIF(m.Direccion,N''),(SELECT CONCAT_WS(N' / ',departamento.Nombre,provincia.Nombre,distrito.Nombre) FROM dbo.UbigeoDistritos AS distrito INNER JOIN dbo.UbigeoProvincias AS provincia ON provincia.CodigoProvincia=distrito.CodigoProvincia INNER JOIN dbo.UbigeoDepartamentos AS departamento ON departamento.CodigoDepartamento=distrito.CodigoDepartamento WHERE distrito.CodigoUbigeo=m.CodigoUbigeo)) AS Informacion, m.FechaRegistro, creador.Nombres AS UsuarioRegistro,
            m.FechaActualizacion, editor.Nombres AS UsuarioActualizacion, cliente.Codigo AS ClienteCodigo, CASE WHEN cliente.TipoEntidad=N'NATURAL' THEN CONCAT(cliente.Nombres,N' ',cliente.Apellidos) ELSE cliente.RazonSocial END AS ClienteNombre,
            m.CentroSAPFICO
        INTO #Pagina FROM dbo.Tienda AS m INNER JOIN dbo.Cliente AS cliente ON cliente.ClienteId=m.ClienteId
        INNER JOIN dbo.AspNetUsers AS creador ON creador.Id = m.UsuarioRegistro
        LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id = m.UsuarioActualizacion
        WHERE (@Patron IS NULL OR m.Codigo LIKE @Patron ESCAPE N'~' OR m.Nombre LIKE @Patron ESCAPE N'~' OR m.CentroSAPFICO LIKE @Patron ESCAPE N'~' OR cliente.Codigo LIKE @Patron ESCAPE N'~' OR CASE WHEN cliente.TipoEntidad=N'NATURAL' THEN CONCAT(cliente.Nombres,N' ',cliente.Apellidos) ELSE cliente.RazonSocial END LIKE @Patron ESCAPE N'~') AND (@SoloActivos = 0 OR m.Activo = 1) AND (@PadreId IS NULL OR m.ClienteId = @PadreId);
        SELECT p.Id, p.Codigo, p.Descripcion, p.Estado, p.Informacion,
            p.FechaRegistro, p.UsuarioRegistro, p.FechaActualizacion, p.UsuarioActualizacion, p.ClienteCodigo, p.ClienteNombre, p.CentroSAPFICO
        FROM #Pagina AS p ORDER BY p.Codigo, p.Id
        OFFSET (CONVERT(BIGINT,@Pagina)-1)*20 ROWS FETCH NEXT 20 ROWS ONLY;
        SELECT COUNT_BIG(1) AS Total FROM #Pagina AS p;
        DROP TABLE #Pagina;
    END TRY
    BEGIN CATCH
        IF OBJECT_ID(N'tempdb..#Pagina') IS NOT NULL DROP TABLE #Pagina;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
GO

-- Fuente: StoreProcedure/spu_MantContactoCliente_Listar.sql
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Lista ContactoCliente, búsqueda SQL y página fija de veinte.
-- =============================================
-- Firma: FRANCO LARA | Create date: 05/11/2026 | Listado y búsqueda por código/nombre del cliente, con veinte filas por página.
-- Firma: FRANCO LARA | Create date: 11/11/2026 | Incluye la tienda del contacto en el listado y en la búsqueda.
-- Firma: FRANCO LARA | Create date: 04/12/2026 | Ordena el listado de contactos por ID numérico antes de paginar y devuelve el centro SAP FICO de la tienda.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_MantContactoCliente_Listar
    @UsuarioId NVARCHAR(128), @Pagina INT = 1, @Busqueda NVARCHAR(200) = NULL,
    @PadreId BIGINT = NULL, @SoloActivos BIT = 0
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF NOT EXISTS
        (
            SELECT 1 FROM dbo.AspNetUsers AS usuario
            INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId = usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId = rol.RoleId
            WHERE usuario.Id = @UsuarioId AND usuario.Activo = 1 AND permiso.CodigoPermiso = N'CLIENTES.CONSULTAR'
        ) THROW 51200, N'[HYT_PERMISO] No tiene permiso para esta operación.', 1;
        IF @Pagina < 1 OR @Pagina > 100000000 THROW 51201, N'[HYT_VALIDACION] Página no válida.', 1;
        DECLARE @Patron NVARCHAR(410) = NULL;
        SET @Busqueda = NULLIF(LTRIM(RTRIM(@Busqueda)), N'');
        IF @Busqueda IS NOT NULL SET @Patron = N'%' + REPLACE(REPLACE(REPLACE(REPLACE(@Busqueda,N'~',N'~~'),N'%',N'~%'),N'_',N'~_'),N'[',N'~[') + N'%';
        SELECT m.ContactoId AS Id, CONVERT(NVARCHAR(40), m.ContactoId) AS Codigo, m.Nombre AS Descripcion, CASE WHEN m.Activo = 1 THEN N'ACTIVO' ELSE N'INACTIVO' END AS Estado,
            N'' AS Informacion, m.FechaRegistro, creador.Nombres AS UsuarioRegistro,
            m.FechaActualizacion, editor.Nombres AS UsuarioActualizacion, cliente.Codigo AS ClienteCodigo, CASE WHEN cliente.TipoEntidad=N'NATURAL' THEN CONCAT(cliente.Nombres,N' ',cliente.Apellidos) ELSE cliente.RazonSocial END AS ClienteNombre, tienda.Nombre AS TiendaNombre, tienda.CentroSAPFICO
        INTO #Pagina FROM dbo.ContactoCliente AS m INNER JOIN dbo.Cliente AS cliente ON cliente.ClienteId=m.ClienteId
        LEFT JOIN dbo.Tienda AS tienda ON tienda.ClienteId=m.ClienteId AND tienda.TiendaId=m.TiendaId
        INNER JOIN dbo.AspNetUsers AS creador ON creador.Id = m.UsuarioRegistro
        LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id = m.UsuarioActualizacion
        WHERE (@Patron IS NULL OR CONVERT(NVARCHAR(40), m.ContactoId) LIKE @Patron ESCAPE N'~' OR m.Nombre LIKE @Patron ESCAPE N'~' OR cliente.Codigo LIKE @Patron ESCAPE N'~' OR CASE WHEN cliente.TipoEntidad=N'NATURAL' THEN CONCAT(cliente.Nombres,N' ',cliente.Apellidos) ELSE cliente.RazonSocial END LIKE @Patron ESCAPE N'~' OR tienda.Nombre LIKE @Patron ESCAPE N'~') AND (@SoloActivos = 0 OR m.Activo = 1) AND (@PadreId IS NULL OR m.ClienteId = @PadreId);
        SELECT p.Id, p.Codigo, p.Descripcion, p.Estado, p.Informacion,
            p.FechaRegistro, p.UsuarioRegistro, p.FechaActualizacion, p.UsuarioActualizacion, p.ClienteCodigo, p.ClienteNombre, p.TiendaNombre, p.CentroSAPFICO
        FROM #Pagina AS p ORDER BY p.Id
        OFFSET (CONVERT(BIGINT,@Pagina)-1)*20 ROWS FETCH NEXT 20 ROWS ONLY;
        SELECT COUNT_BIG(1) AS Total FROM #Pagina AS p;
        DROP TABLE #Pagina;
    END TRY
    BEGIN CATCH
        IF OBJECT_ID(N'tempdb..#Pagina') IS NOT NULL DROP TABLE #Pagina;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
GO

-- Fuente: Script/099_PermisoFiltroClienteTienda.sql
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Habilita al usuario web para consultar el selector de cliente y tienda.
USE [SistemaWebHYT];
GO
GRANT EXECUTE ON OBJECT::dbo.spu_FiltroClienteTienda_Consultar TO hyt_app_executor;
GO

-- Fuente: Script/101_PermisoMarcarSubidaOC.sql
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Autoriza al rol de la aplicación a ejecutar el marcado de subida de OC.
USE [SistemaWebHYT];
GO
GRANT EXECUTE ON OBJECT::dbo.spu_SeguimientoOC_MarcarSubida TO hyt_app_executor;
GO
