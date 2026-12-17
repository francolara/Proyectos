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
