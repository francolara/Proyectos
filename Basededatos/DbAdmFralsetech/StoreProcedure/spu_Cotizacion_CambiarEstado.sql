-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Cambia el estado de la versión vigente: Borrador → Enviada → Aceptada / Rechazada / Vencida. Motivo obligatorio al rechazar.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Cotizacion_CambiarEstado
    @UsuarioId NVARCHAR(128), @CorrelacionId UNIQUEIDENTIFIER, @Id BIGINT, @VersionOriginal BINARY(8),
    @Estado NVARCHAR(12), @Motivo NVARCHAR(500) = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT = 0;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'COTIZACIONES.ESTADO') = 0
            THROW 52000, N'[ADM_PERMISO] No tiene permiso para cambiar el estado de cotizaciones.', 1;
        IF @@TRANCOUNT <> 0 THROW 52002, N'[ADM_VALIDACION] La operación administra su transacción.', 1;
        SET @Motivo = NULLIF(LTRIM(RTRIM(@Motivo)), N'');
        IF @Estado NOT IN (N'ENVIADA', N'ACEPTADA', N'RECHAZADA', N'VENCIDA') THROW 52020, N'[ADM_VALIDACION] Estado no válido.', 1;
        IF @Estado = N'RECHAZADA' AND @Motivo IS NULL THROW 52020, N'[ADM_VALIDACION] Indica el motivo del rechazo.', 1;
        BEGIN TRANSACTION;
        SET @Propia = 1;
        DECLARE @Actual NVARCHAR(12);
        SELECT @Actual = c.Estado FROM dbo.Cotizacion AS c WITH (UPDLOCK, HOLDLOCK)
        WHERE c.CotizacionId = @Id AND c.VersionFila = @VersionOriginal AND c.Vigente = 1;
        IF @Actual IS NULL THROW 52012, N'[ADM_CONCURRENCIA] La cotización cambió o no es la versión vigente. Vuelve a consultarla.', 1;
        IF NOT ((@Actual = N'BORRADOR' AND @Estado = N'ENVIADA')
             OR (@Actual = N'ENVIADA' AND @Estado IN (N'ACEPTADA', N'RECHAZADA', N'VENCIDA'))
             OR (@Actual = N'VENCIDA' AND @Estado IN (N'ACEPTADA', N'RECHAZADA')))
            THROW 52021, N'[ADM_VALIDACION] Ese cambio de estado no está permitido.', 1;
        UPDATE dbo.Cotizacion SET Estado = @Estado, MotivoEstado = @Motivo, FechaActualizacion = SYSUTCDATETIME(), UsuarioActualizacion = @UsuarioId
        WHERE CotizacionId = @Id;
        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @Id);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'Cotizacion', @RegistroId, N'CAMBIAR_ESTADO', @Actual, @Estado, NULL, @Motivo, NULL;
        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @Propia = 1 AND XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
