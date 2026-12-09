-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Bandeja SUNAT: comprobantes emitidos pendientes de firma o envío, con error o baja pendiente; resúmenes y bajas recientes
--                (con ticket por consultar); y conteo por estado SUNAT.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Sunat_Pendientes
    @UsuarioId NVARCHAR(128)
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'COMPROBANTES.CONSULTAR') = 0 THROW 54100, N'[ADM_PERMISO] No tiene permiso para consultar envíos a SUNAT.', 1;
        SELECT TOP (300) comprobante.ComprobanteId AS Id, comprobante.TipoComprobante, comprobante.Serie, comprobante.Numero, comprobante.FechaEmision,
            comprobante.ClienteNombre, comprobante.Moneda, comprobante.Total, comprobante.Estado, comprobante.EstadoSunat,
            CONVERT(BIT, CASE WHEN comprobante.XmlFirmado IS NULL THEN 0 ELSE 1 END) AS TieneXml, comprobante.Intentos, comprobante.CodigoRespuesta, comprobante.MensajeRespuesta
        FROM dbo.Comprobante AS comprobante
        WHERE (comprobante.Estado = N'EMITIDO' AND COALESCE(comprobante.EstadoSunat, N'PENDIENTE') IN (N'PENDIENTE', N'ERROR', N'ENVIADO'))
            OR comprobante.Estado = N'BAJA_PENDIENTE'
        ORDER BY comprobante.FechaEmision, comprobante.TipoComprobante, comprobante.Serie, comprobante.Numero;
        SELECT TOP (50) resumen.ResumenSunatId AS Id, resumen.Tipo, resumen.Identificador, resumen.FechaReferencia, resumen.FechaGeneracion, resumen.Estado,
            resumen.Ticket, resumen.CodigoRespuesta, resumen.MensajeRespuesta, CONVERT(BIT, CASE WHEN resumen.XmlFirmado IS NULL THEN 0 ELSE 1 END) AS TieneXml,
            (SELECT COUNT(1) FROM dbo.ResumenSunatDetalle AS detalle WHERE detalle.ResumenSunatId = resumen.ResumenSunatId) AS Lineas
        FROM dbo.ResumenSunat AS resumen ORDER BY resumen.ResumenSunatId DESC;
        SELECT COALESCE(comprobante.EstadoSunat, N'PENDIENTE') AS EstadoSunat, COUNT_BIG(1) AS Cantidad
        FROM dbo.Comprobante AS comprobante WHERE comprobante.Estado <> N'BORRADOR' GROUP BY COALESCE(comprobante.EstadoSunat, N'PENDIENTE');
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
