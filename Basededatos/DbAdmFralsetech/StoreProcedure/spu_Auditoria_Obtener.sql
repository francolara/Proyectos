-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Detalle de un evento de auditoría; incluye productos, cotizaciones, comprobantes y resúmenes SUNAT.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Auditoria_Obtener
    @UsuarioId NVARCHAR(128), @Id BIGINT
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'AUDITORIA.CONSULTAR') = 0
            THROW 51700, N'[ADM_PERMISO] No tiene permiso para consultar auditoría.', 1;
        SELECT (SELECT evento.EventoId, evento.FechaRegistro, evento.Entidad, evento.Accion, evento.RegistroId,
            referencia.Referencia, CONCAT_WS(N' ', actor.Nombres, NULLIF(actor.Apellidos, N'')) AS Usuario, evento.FechaEvento, evento.Motivo,
            evento.EstadoAnterior, evento.EstadoNuevo, JSON_QUERY(evento.CambiosJson) AS Cambios
        FROM dbo.EventoAuditoria AS evento
        INNER JOIN dbo.AspNetUsers AS actor ON actor.Id = evento.UsuarioId
        LEFT JOIN dbo.AspNetUsers AS afectado ON evento.Entidad IN (N'Usuario', N'AspNetUsers', N'Acceso') AND afectado.Id = evento.RegistroId
        LEFT JOIN dbo.AspNetRoles AS perfil ON evento.Entidad IN (N'Perfil', N'AspNetRoles') AND perfil.Id = evento.RegistroId
        LEFT JOIN dbo.Cliente AS cliente ON evento.Entidad = N'Cliente' AND cliente.ClienteId = TRY_CONVERT(BIGINT, evento.RegistroId)
        LEFT JOIN dbo.ContactoCliente AS contacto ON evento.Entidad = N'ContactoCliente' AND contacto.ContactoId = TRY_CONVERT(BIGINT, evento.RegistroId)
        LEFT JOIN dbo.TipoCambio AS cambio ON evento.Entidad = N'TipoCambio' AND cambio.TipoCambioId = TRY_CONVERT(BIGINT, evento.RegistroId)
        LEFT JOIN dbo.ProductoServicio AS producto ON evento.Entidad = N'ProductoServicio' AND producto.ProductoId = TRY_CONVERT(BIGINT, evento.RegistroId)
        LEFT JOIN dbo.Cotizacion AS cotizacion ON evento.Entidad = N'Cotizacion' AND cotizacion.CotizacionId = TRY_CONVERT(BIGINT, evento.RegistroId)
        LEFT JOIN dbo.Comprobante AS comprobante ON evento.Entidad = N'Comprobante' AND comprobante.ComprobanteId = TRY_CONVERT(BIGINT, evento.RegistroId)
        LEFT JOIN dbo.ResumenSunat AS resumen ON evento.Entidad = N'ResumenSunat' AND resumen.ResumenSunatId = TRY_CONVERT(BIGINT, evento.RegistroId)
        CROSS APPLY (VALUES (COALESCE(afectado.Email, perfil.Name, cliente.Codigo, contacto.Nombre, CONVERT(NVARCHAR(10), cambio.Fecha, 23), producto.Codigo,
            CASE WHEN cotizacion.CotizacionId IS NOT NULL THEN CONCAT(cotizacion.Numero, N' v', cotizacion.Version) END, CASE WHEN comprobante.ComprobanteId IS NOT NULL THEN CONCAT(comprobante.Serie, N'-', COALESCE(CONVERT(NVARCHAR(10), comprobante.Numero), N'borrador')) END, resumen.Identificador, evento.RegistroId))) AS referencia(Referencia)
        WHERE evento.EventoId = @Id FOR JSON PATH, WITHOUT_ARRAY_WRAPPER) AS Datos;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
