-- =============================================
-- Author:        FRANCO LARA
-- Create date:   04/12/2026
-- Description:   Registra o edita un periodo de la programacion de vacaciones. Valida fechas, cruces y concurrencia, con auditoria.
--                Solo se editan periodos en estado PROGRAMADA y los anulados no cuentan para los cruces.
-- =============================================
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_ProgramacionVacacionesHYT_Guardar
    @UsuarioId NVARCHAR(128),
    @TrabajadorId BIGINT,
    @FechaInicio DATE,
    @FechaFin DATE,
    @Observacion NVARCHAR(300) = NULL,
    @ProgramacionVacacionesId BIGINT = NULL,
    @VersionFila BINARY(8) = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId, N'VACACIONES.EDITAR') = 0
            THROW 51000, N'No tiene permiso para programar vacaciones.', 1;

        SET @Observacion = NULLIF(TRIM(@Observacion), N'');
        IF @FechaInicio IS NULL OR @FechaFin IS NULL
            THROW 51000, N'Indique la fecha de inicio y la fecha de fin.', 1;
        IF @FechaFin < @FechaInicio
            THROW 51000, N'La fecha de fin no puede ser anterior a la fecha de inicio.', 1;
        IF @ProgramacionVacacionesId IS NOT NULL AND @VersionFila IS NULL
            THROW 51000, N'El registro cambio. Vuelva a abrirlo.', 1;

        BEGIN TRANSACTION;
        IF NOT EXISTS (
            SELECT 1
            FROM dbo.TrabajadorHYT AS trabajador WITH (UPDLOCK, HOLDLOCK)
            WHERE trabajador.TrabajadorId = @TrabajadorId AND trabajador.Tipo = 'PLANILLA')
            THROW 51000, N'La programacion de vacaciones requiere un trabajador en planilla.', 1;

        DECLARE @Anterior NVARCHAR(MAX);
        IF @ProgramacionVacacionesId IS NOT NULL
        BEGIN
            SET @Anterior = (
                SELECT programacion.TrabajadorId, programacion.FechaInicio, programacion.FechaFin, programacion.Observacion
                FROM dbo.ProgramacionVacacionesHYT AS programacion
                WHERE programacion.ProgramacionVacacionesId = @ProgramacionVacacionesId
                  AND programacion.TrabajadorId = @TrabajadorId
                  AND programacion.VersionFila = @VersionFila
                  AND programacion.Estado = 'PROGRAMADA'
                FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES);

            IF @Anterior IS NULL
                THROW 51000, N'El registro cambio. Vuelva a abrirlo.', 1;
        END;

        IF EXISTS (
            SELECT 1
            FROM dbo.ProgramacionVacacionesHYT AS programacion
            WHERE programacion.TrabajadorId = @TrabajadorId AND programacion.Estado <> 'ANULADA'
              AND (@ProgramacionVacacionesId IS NULL OR programacion.ProgramacionVacacionesId <> @ProgramacionVacacionesId)
              AND programacion.FechaInicio <= @FechaFin AND programacion.FechaFin >= @FechaInicio)
            THROW 51000, N'Las fechas se cruzan con otro periodo programado.', 1;

        DECLARE @Accion NVARCHAR(60) = CASE WHEN @ProgramacionVacacionesId IS NULL THEN N'REGISTRAR' ELSE N'EDITAR' END;
        IF @ProgramacionVacacionesId IS NULL
        BEGIN
            INSERT INTO dbo.ProgramacionVacacionesHYT (TrabajadorId, FechaInicio, FechaFin, Observacion)
            VALUES (@TrabajadorId, @FechaInicio, @FechaFin, @Observacion);
            SET @ProgramacionVacacionesId = SCOPE_IDENTITY();
        END
        ELSE
            UPDATE dbo.ProgramacionVacacionesHYT
            SET FechaInicio = @FechaInicio, FechaFin = @FechaFin, Observacion = @Observacion
            WHERE ProgramacionVacacionesId = @ProgramacionVacacionesId;

        DECLARE @Nuevo NVARCHAR(MAX) = (
            SELECT @TrabajadorId AS TrabajadorId, @FechaInicio AS FechaInicio, @FechaFin AS FechaFin, @Observacion AS Observacion
            FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES);
        DECLARE @Cambios NVARCHAR(MAX) = CONCAT(N'{"Antes":', COALESCE(@Anterior, N'null'), N',"Despues":', @Nuevo, N'}');
        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @ProgramacionVacacionesId);
        DECLARE @CorrelacionId UNIQUEIDENTIFIER = NEWID();
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'ProgramacionVacacionesHYT', @RegistroId,
             @Accion, @CambiosJson = @Cambios;

        COMMIT TRANSACTION;
        SELECT @ProgramacionVacacionesId AS ProgramacionVacacionesId;
    END TRY
    BEGIN CATCH
        IF XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
GO
GRANT EXECUTE ON OBJECT::dbo.spu_ProgramacionVacacionesHYT_Guardar TO hyt_app_executor;
GO
