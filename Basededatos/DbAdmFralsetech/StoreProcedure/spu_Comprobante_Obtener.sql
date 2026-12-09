-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Comprobante completo en JSON (cabecera, ítems, cuotas, referencia, notas de crédito, cotización y envíos a SUNAT); luego su historial.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Comprobante_Obtener
    @UsuarioId NVARCHAR(128), @Id BIGINT
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'COMPROBANTES.CONSULTAR') = 0
            THROW 53300, N'[ADM_PERMISO] No tiene permiso para consultar comprobantes.', 1;
        SELECT (SELECT c.ComprobanteId AS Id, c.TipoComprobante, tipo.Descripcion AS TipoDescripcion, c.Serie, c.Numero, c.Estado, c.FechaEmision, c.FechaVencimiento,
                c.ClienteId, c.ContactoId, c.ClienteTipoDocumento, documento.Abreviatura AS ClienteTipoDocumentoLabel, c.ClienteNumeroDocumento, c.ClienteNombre,
                c.ClienteDireccion, c.ClienteCorreo, cliente.Codigo AS ClienteCodigo, c.Moneda, moneda.Simbolo AS MonedaSimbolo, moneda.NombreLetras AS MonedaLetras,
                c.TipoCambio, c.FormaPago, c.TipoOperacion, c.OrdenCompra, c.CotizacionId, cotizacion.Numero AS CotizacionNumero, c.Observaciones, c.TasaIGV,
                c.OperacionesGravadas, c.OperacionesExoneradas, c.OperacionesInafectas, c.Igv, c.Total, c.MontoLetras, c.CodigoDetraccion,
                detraccion.Descripcion AS DetraccionDescripcion, c.PorcentajeDetraccion, c.MontoDetraccion, c.CuentaDetraccion, c.MontoNetoPendiente,
                c.ReferenciaComprobanteId, referencia.TipoComprobante AS ReferenciaTipo, referencia.Serie AS ReferenciaSerie, referencia.Numero AS ReferenciaNumero,
                referencia.FechaEmision AS ReferenciaFecha, c.MotivoNotaCredito, motivo.Descripcion AS MotivoDescripcion, c.SustentoNotaCredito, c.Avisos,
                c.NombreArchivo, c.HashFirma, CONVERT(BIT, CASE WHEN c.XmlFirmado IS NULL THEN 0 ELSE 1 END) AS TieneXml,
                CONVERT(BIT, CASE WHEN c.CdrZip IS NULL THEN 0 ELSE 1 END) AS TieneCdr, c.EstadoSunat, c.CodigoRespuesta, c.MensajeRespuesta,
                TODATETIMEOFFSET(c.FechaEnvio, 0) AS FechaEnvio, c.Intentos, c.VersionFila,
                TODATETIMEOFFSET(c.FechaRegistro, 0) AS FechaRegistro, creador.Nombres AS UsuarioRegistro,
                TODATETIMEOFFSET(c.FechaActualizacion, 0) AS FechaActualizacion, editor.Nombres AS UsuarioActualizacion,
                (SELECT item.Orden, item.ProductoId, item.Codigo, item.Descripcion, item.UnidadMedida, item.Cantidad, item.ValorUnitario, item.PrecioUnitario,
                        item.AfectacionIGV, item.ValorVenta, item.Igv, item.Importe, item.CodigoDetraccion
                    FROM dbo.ComprobanteItem AS item WHERE item.ComprobanteId = c.ComprobanteId ORDER BY item.Orden FOR JSON PATH) AS Items,
                (SELECT cuota.Numero, cuota.FechaVencimiento, cuota.Monto FROM dbo.ComprobanteCuota AS cuota
                    WHERE cuota.ComprobanteId = c.ComprobanteId ORDER BY cuota.Numero FOR JSON PATH) AS Cuotas,
                (SELECT nota.ComprobanteId AS Id, nota.Serie, nota.Numero, nota.Estado, nota.Total FROM dbo.Comprobante AS nota
                    WHERE nota.ReferenciaComprobanteId = c.ComprobanteId ORDER BY nota.ComprobanteId FOR JSON PATH) AS Notas,
                (SELECT envio.Operacion, envio.Ambiente, envio.Ticket, envio.Exitoso, envio.CodigoRespuesta, envio.Mensaje, TODATETIMEOFFSET(envio.FechaRegistro, 0) AS FechaRegistro
                    FROM dbo.EnvioSunat AS envio WHERE envio.ComprobanteId = c.ComprobanteId ORDER BY envio.EnvioSunatId DESC FOR JSON PATH) AS Envios
            FROM dbo.Comprobante AS c
            INNER JOIN dbo.CatSunatTipoComprobante AS tipo ON tipo.Codigo = c.TipoComprobante
            INNER JOIN dbo.CatSunatTipoDocIdentidad AS documento ON documento.Codigo = c.ClienteTipoDocumento
            INNER JOIN dbo.Moneda AS moneda ON moneda.Codigo = c.Moneda
            INNER JOIN dbo.Cliente AS cliente ON cliente.ClienteId = c.ClienteId
            INNER JOIN dbo.AspNetUsers AS creador ON creador.Id = c.UsuarioRegistro
            LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id = c.UsuarioActualizacion
            LEFT JOIN dbo.Cotizacion AS cotizacion ON cotizacion.CotizacionId = c.CotizacionId
            LEFT JOIN dbo.CatSunatDetraccion AS detraccion ON detraccion.Codigo = c.CodigoDetraccion
            LEFT JOIN dbo.Comprobante AS referencia ON referencia.ComprobanteId = c.ReferenciaComprobanteId
            LEFT JOIN dbo.CatSunatMotivoNotaCredito AS motivo ON motivo.Codigo = c.MotivoNotaCredito
            WHERE c.ComprobanteId = @Id FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES) AS Datos;
        SELECT evento.Accion, CONCAT_WS(N' ', usuario.Nombres, usuario.Apellidos) AS Usuario, evento.FechaRegistro, evento.EstadoAnterior, evento.EstadoNuevo, evento.Motivo
        FROM dbo.EventoAuditoria AS evento INNER JOIN dbo.AspNetUsers AS usuario ON usuario.Id = evento.UsuarioId
        WHERE evento.Entidad = N'Comprobante' AND evento.RegistroId = CONVERT(NVARCHAR(100), @Id)
        ORDER BY evento.FechaRegistro DESC, evento.EventoId DESC;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
