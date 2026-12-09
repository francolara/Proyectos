-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Solicita la baja de un comprobante aceptado por SUNAT. Facturas y sus notas (serie F): genera la comunicación de baja
--                RA-AAAAMMDD-n (hasta 7 días desde la emisión). Boletas y sus notas (serie B): quedan para el siguiente resumen diario (estado 3).
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Sunat_SolicitarBaja
    @UsuarioId NVARCHAR(128), @CorrelacionId UNIQUEIDENTIFIER, @Id BIGINT, @VersionOriginal BINARY(8), @Motivo NVARCHAR(100)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT = 0;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'COMPROBANTES.ANULAR') = 0 THROW 53800, N'[ADM_PERMISO] No tiene permiso para dar de baja comprobantes.', 1;
        IF @@TRANCOUNT <> 0 THROW 53801, N'[ADM_VALIDACION] La operación administra su transacción.', 1;
        SET @Motivo = NULLIF(LTRIM(RTRIM(@Motivo)), N'');
        IF @Motivo IS NULL THROW 53802, N'[ADM_VALIDACION] Indica el motivo de la baja.', 1;
        DECLARE @Hoy DATE = CONVERT(DATE, SYSDATETIMEOFFSET() AT TIME ZONE N'SA Pacific Standard Time');
        BEGIN TRANSACTION;
        SET @Propia = 1;
        DECLARE @Serie NVARCHAR(4), @Fecha DATE, @Estado NVARCHAR(16);
        SELECT @Serie = comprobante.Serie, @Fecha = comprobante.FechaEmision, @Estado = comprobante.Estado
        FROM dbo.Comprobante AS comprobante WITH (UPDLOCK, HOLDLOCK) WHERE comprobante.ComprobanteId = @Id AND comprobante.VersionFila = @VersionOriginal;
        IF @Serie IS NULL THROW 53803, N'[ADM_CONCURRENCIA] El comprobante cambió o ya no existe. Vuelve a consultarlo.', 1;
        IF @Estado NOT IN (N'ACEPTADO', N'OBSERVADO') THROW 53804, N'[ADM_VALIDACION] Solo se da de baja un comprobante aceptado por SUNAT. Si no fue enviado, envíalo primero.', 1;
        IF EXISTS (SELECT 1 FROM dbo.Comprobante AS nota WHERE nota.ReferenciaComprobanteId = @Id AND nota.Estado NOT IN (N'BORRADOR', N'RECHAZADO', N'ANULADO'))
            THROW 53804, N'[ADM_VALIDACION] El comprobante tiene notas de crédito vigentes; da de baja primero las notas.', 1;
        DECLARE @ResumenId BIGINT = NULL;
        IF LEFT(@Serie, 1) = N'F'
        BEGIN
            IF @Fecha < DATEADD(DAY, -7, @Hoy) THROW 53805, N'[ADM_VALIDACION] Pasaron más de 7 días desde la emisión: corrige el comprobante con una nota de crédito.', 1;
            DECLARE @Secuencia INT = 1 + (SELECT COUNT(1) FROM dbo.ResumenSunat AS resumen WITH (UPDLOCK, HOLDLOCK) WHERE resumen.Tipo = 'RA' AND resumen.FechaGeneracion = @Hoy);
            DECLARE @Identificador NVARCHAR(30) = CONCAT(N'RA-', FORMAT(@Hoy, N'yyyyMMdd'), N'-', @Secuencia);
            INSERT INTO dbo.ResumenSunat (Tipo, Identificador, FechaReferencia, FechaGeneracion, UsuarioRegistro) VALUES ('RA', @Identificador, @Fecha, @Hoy, @UsuarioId);
            SET @ResumenId = CONVERT(BIGINT, SCOPE_IDENTITY());
            INSERT INTO dbo.ResumenSunatDetalle (ResumenSunatId, Linea, ComprobanteId, CodigoEstado, Motivo) VALUES (@ResumenId, 1, @Id, '3', @Motivo);
        END;
        UPDATE dbo.Comprobante SET Estado = N'BAJA_PENDIENTE', FechaActualizacion = SYSUTCDATETIME(), UsuarioActualizacion = @UsuarioId WHERE ComprobanteId = @Id;
        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @Id);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'Comprobante', @RegistroId, N'SOLICITAR_BAJA', @Estado, N'BAJA_PENDIENTE', NULL, @Motivo, NULL;
        COMMIT TRANSACTION;
        SELECT @ResumenId AS ResumenId;
    END TRY
    BEGIN CATCH
        IF @Propia = 1 AND XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
