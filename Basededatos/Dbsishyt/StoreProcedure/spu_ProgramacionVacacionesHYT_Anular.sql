-- =============================================
-- Author:        FRANCO LARA
-- Create date:   04/12/2026
-- Description:   Anula un periodo programado de vacaciones con motivo obligatorio. Conserva el registro, controla la version y audita.
-- =============================================
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_ProgramacionVacacionesHYT_Anular
    @UsuarioId NVARCHAR(128),
    @TrabajadorId BIGINT,
    @ProgramacionVacacionesId BIGINT,
    @VersionFila BINARY(8),
    @Motivo NVARCHAR(1000)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId, N'VACACIONES.EDITAR') = 0
            THROW 51000, N'No tiene permiso para programar vacaciones.', 1;

        SET @Motivo = NULLIF(TRIM(@Motivo), N'');
        IF @Motivo IS NULL OR LEN(@Motivo) > 300
            THROW 51000, N'Indique el motivo de la anulacion en hasta 300 caracteres.', 1;
        IF @ProgramacionVacacionesId IS NULL OR @VersionFila IS NULL
            THROW 51000, N'El registro cambio. Vuelva a abrirlo.', 1;

        BEGIN TRANSACTION;
        DECLARE @Anterior NVARCHAR(MAX) = (
            SELECT programacion.TrabajadorId, programacion.FechaInicio, programacion.FechaFin,
                   programacion.Observacion, programacion.Estado
            FROM dbo.ProgramacionVacacionesHYT AS programacion WITH (UPDLOCK, HOLDLOCK)
            WHERE programacion.ProgramacionVacacionesId = @ProgramacionVacacionesId
              AND programacion.TrabajadorId = @TrabajadorId
              AND programacion.VersionFila = @VersionFila
              AND programacion.Estado = 'PROGRAMADA'
            FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES);

        IF @Anterior IS NULL
            THROW 51000, N'El registro cambio. Vuelva a abrirlo.', 1;

        UPDATE dbo.ProgramacionVacacionesHYT
        SET Estado = 'ANULADA', FechaAnulacion = SYSUTCDATETIME(), MotivoAnulacion = @Motivo
        WHERE ProgramacionVacacionesId = @ProgramacionVacacionesId;

        DECLARE @Cambios NVARCHAR(MAX) = CONCAT(N'{"Antes":', @Anterior, N',"Despues":',
            (SELECT @TrabajadorId AS TrabajadorId, programacion.FechaInicio, programacion.FechaFin,
                    programacion.Observacion, programacion.Estado
             FROM dbo.ProgramacionVacacionesHYT AS programacion
             WHERE programacion.ProgramacionVacacionesId = @ProgramacionVacacionesId
             FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES), N'}');
        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @ProgramacionVacacionesId);
        DECLARE @CorrelacionId UNIQUEIDENTIFIER = NEWID();
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'ProgramacionVacacionesHYT', @RegistroId,
             N'ANULAR', @EstadoAnterior = N'PROGRAMADA', @EstadoNuevo = N'ANULADA', @Motivo = @Motivo, @CambiosJson = @Cambios;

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
GRANT EXECUTE ON OBJECT::dbo.spu_ProgramacionVacacionesHYT_Anular TO hyt_app_executor;
GO
