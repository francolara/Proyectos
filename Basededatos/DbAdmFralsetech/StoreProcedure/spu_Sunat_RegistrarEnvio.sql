-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Registra una operación con SUNAT (sendBill, sendSummary o getStatus) y actualiza el comprobante o el resumen:
--                estado, ticket, código y mensaje de respuesta, CDR e intentos. Un resumen aceptado actualiza sus comprobantes
--                (boletas aceptadas o anuladas; bajas anuladas) y uno rechazado los devuelve a pendiente.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Sunat_RegistrarEnvio
    @UsuarioId NVARCHAR(128), @CorrelacionId UNIQUEIDENTIFIER, @Operacion NVARCHAR(20), @Ambiente NVARCHAR(12),
    @ComprobanteId BIGINT = NULL, @ResumenId BIGINT = NULL, @NombreArchivo NVARCHAR(60), @Ticket NVARCHAR(60) = NULL,
    @Exitoso BIT, @CodigoRespuesta NVARCHAR(10) = NULL, @Mensaje NVARCHAR(2000) = NULL, @CdrZip VARBINARY(MAX) = NULL,
    @Estado NVARCHAR(16) = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT = 0;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'COMPROBANTES.EMITIR') = 0 THROW 53600, N'[ADM_PERMISO] No tiene permiso para enviar comprobantes a SUNAT.', 1;
        IF @Operacion NOT IN (N'SEND_BILL', N'SEND_SUMMARY', N'GET_STATUS') THROW 53601, N'[ADM_VALIDACION] Operación SUNAT no válida.', 1;
        IF (@ComprobanteId IS NULL AND @ResumenId IS NULL) OR (@ComprobanteId IS NOT NULL AND @ResumenId IS NOT NULL)
            THROW 53601, N'[ADM_VALIDACION] Indica el comprobante o el resumen.', 1;
        IF @@TRANCOUNT <> 0 THROW 53602, N'[ADM_VALIDACION] La operación administra su transacción.', 1;
        BEGIN TRANSACTION;
        SET @Propia = 1;
        INSERT INTO dbo.EnvioSunat (Operacion, Ambiente, ComprobanteId, ResumenSunatId, NombreArchivo, Ticket, Exitoso, CodigoRespuesta, Mensaje, UsuarioRegistro)
        VALUES (@Operacion, @Ambiente, @ComprobanteId, @ResumenId, @NombreArchivo, @Ticket, @Exitoso, @CodigoRespuesta, LEFT(@Mensaje, 2000), @UsuarioId);
        DECLARE @RegistroId NVARCHAR(100), @Anterior NVARCHAR(12);
        IF @ComprobanteId IS NOT NULL
        BEGIN
            -- @Estado: ACEPTADO, OBSERVADO o RECHAZADO cuando SUNAT respondió; NULL si falló la comunicación (queda para reintento).
            IF @Estado IS NOT NULL AND @Estado NOT IN (N'ACEPTADO', N'OBSERVADO', N'RECHAZADO') THROW 53603, N'[ADM_VALIDACION] Estado de respuesta no válido.', 1;
            SELECT @Anterior = comprobante.Estado FROM dbo.Comprobante AS comprobante WITH (UPDLOCK) WHERE comprobante.ComprobanteId = @ComprobanteId;
            IF @Anterior IS NULL THROW 53604, N'[ADM_VALIDACION] El comprobante no existe.', 1;
            UPDATE dbo.Comprobante SET Estado = COALESCE(@Estado, Estado), EstadoSunat = COALESCE(@Estado, N'ERROR'),
                CodigoRespuesta = @CodigoRespuesta, MensajeRespuesta = LEFT(@Mensaje, 2000), CdrZip = COALESCE(@CdrZip, CdrZip),
                FechaEnvio = SYSUTCDATETIME(), Intentos = Intentos + 1
            WHERE ComprobanteId = @ComprobanteId;
            SET @RegistroId = CONVERT(NVARCHAR(100), @ComprobanteId);
            IF @Estado IS NOT NULL
                EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'Comprobante', @RegistroId, N'SUNAT', @Anterior, @Estado, NULL, @Mensaje, NULL;
        END
        ELSE
        BEGIN
            -- @Estado del resumen: ENVIADO (ticket recibido), ACEPTADO, RECHAZADO; NULL mantiene el estado (error de comunicación o en proceso).
            IF @Estado IS NOT NULL AND @Estado NOT IN (N'ENVIADO', N'ACEPTADO', N'RECHAZADO') THROW 53603, N'[ADM_VALIDACION] Estado de resumen no válido.', 1;
            DECLARE @Tipo CHAR(2);
            SELECT @Anterior = resumen.Estado, @Tipo = resumen.Tipo FROM dbo.ResumenSunat AS resumen WITH (UPDLOCK) WHERE resumen.ResumenSunatId = @ResumenId;
            IF @Anterior IS NULL THROW 53604, N'[ADM_VALIDACION] El resumen no existe.', 1;
            UPDATE dbo.ResumenSunat SET Estado = COALESCE(@Estado, Estado), Ticket = COALESCE(@Ticket, Ticket), CodigoRespuesta = COALESCE(@CodigoRespuesta, CodigoRespuesta),
                MensajeRespuesta = COALESCE(LEFT(@Mensaje, 2000), MensajeRespuesta), CdrZip = COALESCE(@CdrZip, CdrZip), FechaActualizacion = SYSUTCDATETIME()
            WHERE ResumenSunatId = @ResumenId;
            IF @Estado = N'ENVIADO'
                UPDATE comprobante SET EstadoSunat = N'ENVIADO', FechaEnvio = SYSUTCDATETIME(), Intentos = comprobante.Intentos + 1
                FROM dbo.Comprobante AS comprobante INNER JOIN dbo.ResumenSunatDetalle AS detalle ON detalle.ComprobanteId = comprobante.ComprobanteId
                WHERE detalle.ResumenSunatId = @ResumenId AND detalle.CodigoEstado <> '3' AND @Tipo = 'RC';
            IF @Estado = N'ACEPTADO'
            BEGIN
                UPDATE comprobante SET Estado = CASE WHEN detalle.CodigoEstado = '3' OR @Tipo = 'RA' THEN N'ANULADO' ELSE N'ACEPTADO' END,
                    EstadoSunat = CASE WHEN detalle.CodigoEstado = '3' OR @Tipo = 'RA' THEN N'ANULADO' ELSE N'ACEPTADO' END,
                    CodigoRespuesta = @CodigoRespuesta, MensajeRespuesta = LEFT(@Mensaje, 2000)
                FROM dbo.Comprobante AS comprobante INNER JOIN dbo.ResumenSunatDetalle AS detalle ON detalle.ComprobanteId = comprobante.ComprobanteId
                WHERE detalle.ResumenSunatId = @ResumenId;
            END;
            IF @Estado = N'RECHAZADO'
                UPDATE comprobante SET Estado = CASE WHEN comprobante.Estado = N'BAJA_PENDIENTE' THEN N'ACEPTADO' ELSE comprobante.Estado END,
                    EstadoSunat = CASE WHEN comprobante.Estado = N'BAJA_PENDIENTE' THEN N'ACEPTADO' ELSE N'ERROR' END,
                    CodigoRespuesta = @CodigoRespuesta, MensajeRespuesta = LEFT(@Mensaje, 2000)
                FROM dbo.Comprobante AS comprobante INNER JOIN dbo.ResumenSunatDetalle AS detalle ON detalle.ComprobanteId = comprobante.ComprobanteId
                WHERE detalle.ResumenSunatId = @ResumenId;
            SET @RegistroId = CONVERT(NVARCHAR(100), @ResumenId);
            IF @Estado IS NOT NULL AND @Estado <> @Anterior
                EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'ResumenSunat', @RegistroId, N'SUNAT', @Anterior, @Estado, NULL, @Mensaje, NULL;
        END;
        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @Propia = 1 AND XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
