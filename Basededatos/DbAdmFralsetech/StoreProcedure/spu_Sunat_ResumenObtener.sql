-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Resumen diario o comunicación de baja en JSON, con sus líneas y los datos de cada comprobante para armar el XML.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Sunat_ResumenObtener
    @UsuarioId NVARCHAR(128), @Id BIGINT
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'COMPROBANTES.CONSULTAR') = 0 THROW 53900, N'[ADM_PERMISO] No tiene permiso para consultar resúmenes.', 1;
        SELECT (SELECT resumen.ResumenSunatId AS Id, resumen.Tipo, resumen.Identificador, resumen.FechaReferencia, resumen.FechaGeneracion, resumen.Estado,
                resumen.Ticket, resumen.CodigoRespuesta, resumen.MensajeRespuesta, CONVERT(BIT, CASE WHEN resumen.XmlFirmado IS NULL THEN 0 ELSE 1 END) AS TieneXml,
                CONVERT(BIT, CASE WHEN resumen.CdrZip IS NULL THEN 0 ELSE 1 END) AS TieneCdr, TODATETIMEOFFSET(resumen.FechaRegistro, 0) AS FechaRegistro,
                (SELECT detalle.Linea, detalle.CodigoEstado, detalle.Motivo, comprobante.ComprobanteId, comprobante.TipoComprobante, comprobante.Serie, comprobante.Numero,
                        comprobante.ClienteTipoDocumento, comprobante.ClienteNumeroDocumento, comprobante.Moneda, comprobante.Total, comprobante.OperacionesGravadas,
                        comprobante.OperacionesExoneradas, comprobante.OperacionesInafectas, comprobante.Igv, comprobante.TasaIGV, comprobante.Estado,
                        referencia.TipoComprobante AS ReferenciaTipo, referencia.Serie AS ReferenciaSerie, referencia.Numero AS ReferenciaNumero
                    FROM dbo.ResumenSunatDetalle AS detalle
                    INNER JOIN dbo.Comprobante AS comprobante ON comprobante.ComprobanteId = detalle.ComprobanteId
                    LEFT JOIN dbo.Comprobante AS referencia ON referencia.ComprobanteId = comprobante.ReferenciaComprobanteId
                    WHERE detalle.ResumenSunatId = resumen.ResumenSunatId ORDER BY detalle.Linea FOR JSON PATH) AS Lineas
            FROM dbo.ResumenSunat AS resumen WHERE resumen.ResumenSunatId = @Id FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES) AS Datos;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
