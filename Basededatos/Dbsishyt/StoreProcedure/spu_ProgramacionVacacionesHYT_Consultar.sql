-- =============================================
-- Author:        FRANCO LARA
-- Create date:   04/12/2026
-- Description:   Lista la programacion de vacaciones de un trabajador con los dias calendario, el estado,
--                el motivo de anulacion y el estado de la salida de vacaciones generada al marcarla como tomada.
-- =============================================
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_ProgramacionVacacionesHYT_Consultar
    @UsuarioId NVARCHAR(128),
    @TrabajadorId BIGINT
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId, N'VACACIONES.CONSULTAR') = 0
            THROW 51000, N'No tiene permiso para consultar vacaciones.', 1;

        SELECT programacion.ProgramacionVacacionesId, programacion.FechaInicio, programacion.FechaFin,
               DATEDIFF(DAY, programacion.FechaInicio, programacion.FechaFin) + 1 AS Dias,
               programacion.Observacion, programacion.Estado, programacion.FechaAnulacion,
               programacion.MotivoAnulacion, programacion.VacacionesId, vacacion.Estado AS EstadoSalida,
               programacion.VersionFila
        FROM dbo.ProgramacionVacacionesHYT AS programacion
        LEFT JOIN dbo.VacacionesHYT AS vacacion ON vacacion.VacacionesId = programacion.VacacionesId
        WHERE programacion.TrabajadorId = @TrabajadorId
        ORDER BY programacion.FechaInicio, programacion.ProgramacionVacacionesId;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
GO
GRANT EXECUTE ON OBJECT::dbo.spu_ProgramacionVacacionesHYT_Consultar TO hyt_app_executor;
GO
