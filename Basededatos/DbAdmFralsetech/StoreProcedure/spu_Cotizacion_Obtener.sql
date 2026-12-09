-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Cotización completa en JSON: cabecera, cliente, contacto, ítems, hitos, secciones, versiones y comprobantes vinculados; luego su historial.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Cotizacion_Obtener
    @UsuarioId NVARCHAR(128), @Id BIGINT
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'COTIZACIONES.CONSULTAR') = 0
            THROW 52000, N'[ADM_PERMISO] No tiene permiso para consultar cotizaciones.', 1;
        DECLARE @Hoy DATE = CONVERT(DATE, SYSDATETIMEOFFSET() AT TIME ZONE N'SA Pacific Standard Time');
        SELECT (SELECT c.CotizacionId AS Id, c.Numero, c.Version, c.Vigente,
                CASE WHEN c.Estado = N'ENVIADA' AND DATEADD(DAY, c.ValidezDias, c.FechaEmision) < @Hoy THEN N'VENCIDA' ELSE c.Estado END AS Estado,
                c.Estado AS EstadoRegistrado, c.ClienteId, c.ContactoId, c.FechaEmision, c.ValidezDias, DATEADD(DAY, c.ValidezDias, c.FechaEmision) AS FechaVencimiento,
                c.Moneda, moneda.Simbolo AS MonedaSimbolo, moneda.NombreLetras AS MonedaLetras, c.PreciosIncluyenIGV, c.TasaIGV, c.Asunto, c.Resumen,
                c.CondicionesPago, c.PlazoEntrega, c.Consideraciones, c.NombreFirmante, c.CargoFirmante, c.Subtotal, c.Igv, c.Total,
                c.CodigoDetraccion, detraccion.Porcentaje AS PorcentajeDetraccion, c.MotivoEstado, c.VersionFila,
                cliente.Codigo AS ClienteCodigo, cliente.TipoIdentificacion AS ClienteTipoDocumento, tipo.Abreviatura AS ClienteTipoDocumentoLabel,
                cliente.NumeroIdentificacion AS ClienteNumeroDocumento,
                CASE WHEN cliente.TipoEntidad = N'NATURAL' THEN CONCAT_WS(N' ', cliente.Nombres, cliente.Apellidos) ELSE cliente.RazonSocial END AS ClienteNombre,
                NULLIF(CONCAT_WS(N' - ', NULLIF(cliente.DireccionFiscal, N''), ubicacion.Texto), N'') AS ClienteDireccion,
                contacto.Nombre AS ContactoNombre, contacto.Cargo AS ContactoCargo, contacto.Correo AS ContactoCorreo, contacto.Telefono AS ContactoTelefono,
                TODATETIMEOFFSET(c.FechaRegistro, 0) AS FechaRegistro, creador.Nombres AS UsuarioRegistro, TODATETIMEOFFSET(c.FechaActualizacion, 0) AS FechaActualizacion, editor.Nombres AS UsuarioActualizacion,
                (SELECT item.Orden, item.Seccion, item.ProductoId, producto.Codigo AS ProductoCodigo, item.Descripcion, item.DescripcionLarga, item.Modalidad,
                        item.Cantidad, item.UnidadMedida, item.PrecioUnitario, item.Importe, item.AfectacionIGV, item.CodigoDetraccion, item.Opcional
                    FROM dbo.CotizacionItem AS item LEFT JOIN dbo.ProductoServicio AS producto ON producto.ProductoId = item.ProductoId
                    WHERE item.CotizacionId = c.CotizacionId ORDER BY item.Orden FOR JSON PATH) AS Items,
                (SELECT hito.Orden, hito.Descripcion, hito.Porcentaje, hito.ComprobanteId FROM dbo.CotizacionHito AS hito
                    WHERE hito.CotizacionId = c.CotizacionId ORDER BY hito.Orden FOR JSON PATH) AS Hitos,
                (SELECT seccion.Orden, seccion.Titulo, seccion.Contenido FROM dbo.CotizacionSeccion AS seccion
                    WHERE seccion.CotizacionId = c.CotizacionId ORDER BY seccion.Orden FOR JSON PATH) AS Secciones,
                (SELECT otra.CotizacionId AS Id, otra.Version, otra.Estado, otra.FechaEmision, otra.Total FROM dbo.Cotizacion AS otra
                    WHERE otra.Numero = c.Numero ORDER BY otra.Version FOR JSON PATH) AS Versiones,
                (SELECT comprobante.ComprobanteId AS Id, comprobante.TipoComprobante, comprobante.Serie, comprobante.Numero, comprobante.Estado, comprobante.Total
                    FROM dbo.Comprobante AS comprobante WHERE comprobante.CotizacionId IN (SELECT version.CotizacionId FROM dbo.Cotizacion AS version WHERE version.Numero = c.Numero)
                    ORDER BY comprobante.ComprobanteId FOR JSON PATH) AS Comprobantes
            FROM dbo.Cotizacion AS c
            INNER JOIN dbo.Moneda AS moneda ON moneda.Codigo = c.Moneda
            INNER JOIN dbo.Cliente AS cliente ON cliente.ClienteId = c.ClienteId
            INNER JOIN dbo.CatSunatTipoDocIdentidad AS tipo ON tipo.Codigo = cliente.TipoIdentificacion
            LEFT JOIN dbo.ContactoCliente AS contacto ON contacto.ContactoId = c.ContactoId
            LEFT JOIN dbo.CatSunatDetraccion AS detraccion ON detraccion.Codigo = c.CodigoDetraccion
            INNER JOIN dbo.AspNetUsers AS creador ON creador.Id = c.UsuarioRegistro
            LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id = c.UsuarioActualizacion
            OUTER APPLY (SELECT CONCAT_WS(N' - ', distrito.Nombre, provincia.Nombre, departamento.Nombre) AS Texto
                FROM dbo.UbigeoDistritos AS distrito
                INNER JOIN dbo.UbigeoProvincias AS provincia ON provincia.CodigoProvincia = distrito.CodigoProvincia
                INNER JOIN dbo.UbigeoDepartamentos AS departamento ON departamento.CodigoDepartamento = distrito.CodigoDepartamento
                WHERE distrito.CodigoUbigeo = cliente.CodigoUbigeo) AS ubicacion
            WHERE c.CotizacionId = @Id FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES) AS Datos;
        SELECT evento.Accion, CONCAT_WS(N' ', usuario.Nombres, usuario.Apellidos) AS Usuario, evento.FechaRegistro, evento.EstadoAnterior, evento.EstadoNuevo, evento.Motivo
        FROM dbo.EventoAuditoria AS evento INNER JOIN dbo.AspNetUsers AS usuario ON usuario.Id = evento.UsuarioId
        WHERE evento.Entidad = N'Cotizacion' AND evento.RegistroId IN
            (SELECT CONVERT(NVARCHAR(100), version.CotizacionId) FROM dbo.Cotizacion AS version
             WHERE version.Numero = (SELECT actual.Numero FROM dbo.Cotizacion AS actual WHERE actual.CotizacionId = @Id))
        ORDER BY evento.FechaRegistro DESC, evento.EventoId DESC;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
