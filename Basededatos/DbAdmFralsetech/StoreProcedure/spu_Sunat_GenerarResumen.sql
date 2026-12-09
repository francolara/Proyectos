-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Genera el resumen diario (RC-AAAAMMDD-n) de las boletas y sus notas de crédito de una fecha de emisión:
--                informa las pendientes (estado 1) y las anulaciones solicitadas de boletas ya aceptadas (estado 3). Hasta 500 líneas.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Sunat_GenerarResumen
    @UsuarioId NVARCHAR(128), @CorrelacionId UNIQUEIDENTIFIER, @Fecha DATE
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT = 0;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'COMPROBANTES.EMITIR') = 0 THROW 53700, N'[ADM_PERMISO] No tiene permiso para generar resúmenes.', 1;
        IF @@TRANCOUNT <> 0 THROW 53701, N'[ADM_VALIDACION] La operación administra su transacción.', 1;
        DECLARE @Hoy DATE = CONVERT(DATE, SYSDATETIMEOFFSET() AT TIME ZONE N'SA Pacific Standard Time');
        IF @Fecha IS NULL OR @Fecha > @Hoy THROW 53702, N'[ADM_VALIDACION] Indica una fecha de emisión que no sea futura.', 1;
        BEGIN TRANSACTION;
        SET @Propia = 1;
        DECLARE @Lineas TABLE (Linea SMALLINT IDENTITY(1,1), ComprobanteId BIGINT, CodigoEstado CHAR(1));
        INSERT INTO @Lineas (ComprobanteId, CodigoEstado)
        SELECT TOP (500) comprobante.ComprobanteId, CASE WHEN comprobante.Estado = N'BAJA_PENDIENTE' THEN '3' ELSE '1' END
        FROM dbo.Comprobante AS comprobante WITH (UPDLOCK, HOLDLOCK)
        WHERE comprobante.FechaEmision = @Fecha AND comprobante.Serie LIKE N'B%' AND comprobante.TipoComprobante IN ('03', '07')
            AND ((comprobante.Estado = N'EMITIDO' AND comprobante.EstadoSunat IN (N'PENDIENTE', N'ERROR') AND comprobante.XmlFirmado IS NOT NULL)
                OR (comprobante.Estado = N'BAJA_PENDIENTE' AND comprobante.EstadoSunat = N'ACEPTADO'))
            AND NOT EXISTS (SELECT 1 FROM dbo.ResumenSunatDetalle AS detalle INNER JOIN dbo.ResumenSunat AS resumen ON resumen.ResumenSunatId = detalle.ResumenSunatId
                WHERE detalle.ComprobanteId = comprobante.ComprobanteId AND resumen.Estado IN (N'GENERADO', N'ENVIADO')
                    AND detalle.CodigoEstado = CASE WHEN comprobante.Estado = N'BAJA_PENDIENTE' THEN '3' ELSE '1' END)
        ORDER BY comprobante.TipoComprobante, comprobante.Serie, comprobante.Numero;
        IF NOT EXISTS (SELECT 1 FROM @Lineas) THROW 53703, N'[ADM_VALIDACION] No hay boletas firmadas pendientes ni anulaciones para esa fecha.', 1;
        DECLARE @Secuencia INT = 1 + (SELECT COUNT(1) FROM dbo.ResumenSunat AS resumen WITH (UPDLOCK, HOLDLOCK) WHERE resumen.Tipo = 'RC' AND resumen.FechaGeneracion = @Hoy);
        DECLARE @Identificador NVARCHAR(30) = CONCAT(N'RC-', FORMAT(@Hoy, N'yyyyMMdd'), N'-', @Secuencia);
        INSERT INTO dbo.ResumenSunat (Tipo, Identificador, FechaReferencia, FechaGeneracion, UsuarioRegistro) VALUES ('RC', @Identificador, @Fecha, @Hoy, @UsuarioId);
        DECLARE @Id BIGINT = CONVERT(BIGINT, SCOPE_IDENTITY());
        INSERT INTO dbo.ResumenSunatDetalle (ResumenSunatId, Linea, ComprobanteId, CodigoEstado) SELECT @Id, linea.Linea, linea.ComprobanteId, linea.CodigoEstado FROM @Lineas AS linea;
        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @Id);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'ResumenSunat', @RegistroId, N'CREAR', NULL, N'GENERADO', NULL, @Identificador, NULL;
        COMMIT TRANSACTION;
        SELECT @Id AS Id;
    END TRY
    BEGIN CATCH
        IF @Propia = 1 AND XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
