-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Emite un comprobante en borrador: asigna el siguiente número de la serie bajo bloqueo, fija el nombre del archivo SUNAT
--                (RUC-TT-SERIE-NUMERO), deja el envío pendiente y marca como facturada la cotización vinculada.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Comprobante_Emitir
    @UsuarioId NVARCHAR(128), @CorrelacionId UNIQUEIDENTIFIER, @Id BIGINT, @VersionOriginal BINARY(8)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT = 0;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'COMPROBANTES.EMITIR') = 0 THROW 53100, N'[ADM_PERMISO] No tiene permiso para emitir comprobantes.', 1;
        IF @@TRANCOUNT <> 0 THROW 53101, N'[ADM_VALIDACION] La operación administra su transacción.', 1;
        DECLARE @Hoy DATE = CONVERT(DATE, SYSDATETIMEOFFSET() AT TIME ZONE N'SA Pacific Standard Time');
        DECLARE @Ruc NVARCHAR(11) = (SELECT empresa.Ruc FROM dbo.ConfiguracionEmpresa AS empresa WHERE empresa.Id = 1);
        BEGIN TRANSACTION;
        SET @Propia = 1;
        DECLARE @Tipo CHAR(2), @Serie NVARCHAR(4), @Fecha DATE, @CotizacionId BIGINT, @Estado NVARCHAR(16);
        SELECT @Tipo = comprobante.TipoComprobante, @Serie = comprobante.Serie, @Fecha = comprobante.FechaEmision, @CotizacionId = comprobante.CotizacionId,
            @Estado = comprobante.Estado
        FROM dbo.Comprobante AS comprobante WITH (UPDLOCK, HOLDLOCK)
        WHERE comprobante.ComprobanteId = @Id AND comprobante.VersionFila = @VersionOriginal;
        IF @Tipo IS NULL THROW 53102, N'[ADM_CONCURRENCIA] El comprobante cambió o ya no existe. Vuelve a consultarlo.', 1;
        IF @Estado <> N'BORRADOR' THROW 53103, N'[ADM_VALIDACION] El comprobante ya fue emitido.', 1;
        IF @Fecha > @Hoy THROW 53104, N'[ADM_VALIDACION] No se emite con fecha futura. Corrige la fecha de emisión.', 1;
        IF @Fecha < DATEADD(DAY, -2, @Hoy) THROW 53104, N'[ADM_VALIDACION] La fecha de emisión tiene más de dos días. Actualízala antes de emitir para enviarla a SUNAT a tiempo.', 1;
        IF @Ruc IS NULL OR @Ruc NOT LIKE REPLICATE(N'[0-9]', 11) THROW 53105, N'[ADM_VALIDACION] Registra el RUC de la empresa antes de emitir.', 1;
        DECLARE @Numero BIGINT;
        UPDATE dbo.SerieComprobante WITH (UPDLOCK, HOLDLOCK) SET @Numero = UltimoNumero = UltimoNumero + 1
        WHERE Tipo = @Tipo AND Serie = @Serie AND Activo = 1;
        IF @Numero IS NULL THROW 53106, N'[ADM_VALIDACION] La serie ya no está activa. Elige otra serie en el borrador.', 1;
        IF @Numero > 99999999 THROW 53106, N'[ADM_VALIDACION] La serie llegó a su número máximo. Registra una nueva serie.', 1;
        UPDATE dbo.Comprobante SET Numero = @Numero, Estado = N'EMITIDO', EstadoSunat = N'PENDIENTE',
            NombreArchivo = CONCAT(@Ruc, N'-', @Tipo, N'-', @Serie, N'-', @Numero), FechaActualizacion = SYSUTCDATETIME(), UsuarioActualizacion = @UsuarioId
        WHERE ComprobanteId = @Id;
        IF @CotizacionId IS NOT NULL AND EXISTS (SELECT 1 FROM dbo.Cotizacion AS cotizacion WHERE cotizacion.CotizacionId = @CotizacionId AND cotizacion.Estado = N'ACEPTADA')
        BEGIN
            UPDATE dbo.Cotizacion SET Estado = N'FACTURADA', FechaActualizacion = SYSUTCDATETIME(), UsuarioActualizacion = @UsuarioId WHERE CotizacionId = @CotizacionId;
            DECLARE @CotizacionRegistro NVARCHAR(100) = CONVERT(NVARCHAR(100), @CotizacionId), @Motivo NVARCHAR(500) = CONCAT(N'Comprobante ', @Serie, N'-', @Numero);
            EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'Cotizacion', @CotizacionRegistro, N'FACTURAR', N'ACEPTADA', N'FACTURADA', NULL, @Motivo, NULL;
        END;
        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @Id), @Detalle NVARCHAR(500) = CONCAT(@Serie, N'-', @Numero);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'Comprobante', @RegistroId, N'EMITIR', N'BORRADOR', N'EMITIDO', NULL, @Detalle, NULL;
        COMMIT TRANSACTION;
        SELECT @Numero AS Numero;
    END TRY
    BEGIN CATCH
        IF @Propia = 1 AND XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
