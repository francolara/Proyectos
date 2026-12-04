-- =============================================
-- Author:        FRANCO LARA
-- Create date:   04/12/2026
-- Description:   Marca un periodo programado como tomado: registra la salida APROBADA en VacacionesHYT dentro del periodo
--                de dias reconocidos elegido, con las mismas validaciones de ingreso, cruces y saldo, y la vincula a la programacion.
-- =============================================
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_ProgramacionVacacionesHYT_Tomar
    @UsuarioId NVARCHAR(128),
    @TrabajadorId BIGINT,
    @ProgramacionVacacionesId BIGINT,
    @VersionFila BINARY(8),
    @PeriodoVacacionesId BIGINT
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId, N'VACACIONES.EDITAR') = 0
            THROW 51000, N'No tiene permiso para guardar vacaciones.', 1;
        IF @ProgramacionVacacionesId IS NULL OR @VersionFila IS NULL
            THROW 51000, N'El registro cambio. Vuelva a abrirlo.', 1;

        BEGIN TRANSACTION;
        DECLARE @FechaIngreso DATE;
        SELECT @FechaIngreso = trabajador.FechaIngreso
        FROM dbo.TrabajadorHYT AS trabajador WITH (UPDLOCK, HOLDLOCK)
        WHERE trabajador.TrabajadorId = @TrabajadorId AND trabajador.Tipo = 'PLANILLA';

        DECLARE @FechaInicio DATE, @FechaFin DATE;
        SELECT @FechaInicio = programacion.FechaInicio, @FechaFin = programacion.FechaFin
        FROM dbo.ProgramacionVacacionesHYT AS programacion WITH (UPDLOCK, HOLDLOCK)
        WHERE programacion.ProgramacionVacacionesId = @ProgramacionVacacionesId
          AND programacion.TrabajadorId = @TrabajadorId
          AND programacion.VersionFila = @VersionFila
          AND programacion.Estado = 'PROGRAMADA';

        IF @FechaInicio IS NULL
            THROW 51000, N'El registro cambio. Vuelva a abrirlo.', 1;
        IF @FechaIngreso IS NULL OR @FechaInicio < @FechaIngreso
            THROW 51000, N'Las vacaciones requieren un trabajador en planilla y fechas desde su ingreso.', 1;

        DECLARE @DiasPeriodo INT = DATEDIFF(DAY, @FechaInicio, @FechaFin) + 1;
        IF @DiasPeriodo > 32767
            THROW 51000, N'Revise las fechas, los dias y el estado de las vacaciones.', 1;

        DECLARE @Reconocidos INT;
        SELECT @Reconocidos = periodo.DiasReconocidos
        FROM dbo.PeriodoVacacionesHYT AS periodo
        WHERE periodo.PeriodoVacacionesId = @PeriodoVacacionesId AND periodo.TrabajadorId = @TrabajadorId;

        IF @Reconocidos IS NULL
            THROW 51000, N'El periodo no corresponde al trabajador.', 1;

        IF EXISTS (
            SELECT 1
            FROM dbo.VacacionesHYT AS vacacion
            INNER JOIN dbo.PeriodoVacacionesHYT AS periodo ON periodo.PeriodoVacacionesId = vacacion.PeriodoVacacionesId
            WHERE periodo.TrabajadorId = @TrabajadorId AND vacacion.Estado <> 'ANULADA'
              AND vacacion.FechaInicio <= @FechaFin AND vacacion.FechaFin >= @FechaInicio)
            THROW 51000, N'Las fechas se superponen con otras vacaciones registradas.', 1;

        DECLARE @Asignados INT;
        SELECT @Asignados = COALESCE(SUM(CONVERT(INT, vacacion.Dias)), 0)
        FROM dbo.VacacionesHYT AS vacacion
        WHERE vacacion.PeriodoVacacionesId = @PeriodoVacacionesId AND vacacion.Estado = 'APROBADA';

        IF @DiasPeriodo > @Reconocidos - @Asignados
            THROW 51000, N'Los dias exceden el saldo disponible del periodo.', 1;

        INSERT INTO dbo.VacacionesHYT (PeriodoVacacionesId, FechaInicio, FechaFin, Dias, Estado)
        VALUES (@PeriodoVacacionesId, @FechaInicio, @FechaFin, CONVERT(SMALLINT, @DiasPeriodo), 'APROBADA');
        DECLARE @VacacionesId BIGINT = SCOPE_IDENTITY();

        UPDATE dbo.ProgramacionVacacionesHYT
        SET Estado = 'TOMADA', VacacionesId = @VacacionesId
        WHERE ProgramacionVacacionesId = @ProgramacionVacacionesId;

        DECLARE @CorrelacionId UNIQUEIDENTIFIER = NEWID();
        DECLARE @SalidaId NVARCHAR(100) = CONVERT(NVARCHAR(100), @VacacionesId);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'VacacionesHYT', @SalidaId,
             N'GUARDAR', NULL, N'APROBADA';

        DECLARE @Cambios NVARCHAR(MAX) = (
            SELECT @TrabajadorId AS TrabajadorId, @FechaInicio AS FechaInicio, @FechaFin AS FechaFin,
                   @PeriodoVacacionesId AS PeriodoVacacionesId, @VacacionesId AS VacacionesId
            FOR JSON PATH, WITHOUT_ARRAY_WRAPPER);
        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @ProgramacionVacacionesId);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'ProgramacionVacacionesHYT', @RegistroId,
             N'TOMAR', @EstadoAnterior = N'PROGRAMADA', @EstadoNuevo = N'TOMADA', @CambiosJson = @Cambios;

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
GRANT EXECUTE ON OBJECT::dbo.spu_ProgramacionVacacionesHYT_Tomar TO hyt_app_executor;
GO
