-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Consulta paginada de auditoría con referencia legible por módulo; incluye productos, cotizaciones, comprobantes y resúmenes SUNAT.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Auditoria_Listar
    @UsuarioId NVARCHAR(128), @Desde DATETIME2(3), @HastaExclusiva DATETIME2(3),
    @Busqueda NVARCHAR(200) = NULL, @ActorFiltro NVARCHAR(128) = NULL,
    @Entidad NVARCHAR(128) = NULL, @Accion NVARCHAR(60) = NULL, @Pagina INT = 1
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'AUDITORIA.CONSULTAR') = 0
            THROW 51700, N'[ADM_PERMISO] No tiene permiso para consultar auditoría.', 1;
        IF @Pagina < 1 OR @Desde IS NULL OR @HastaExclusiva IS NULL OR @HastaExclusiva <= @Desde
            THROW 51700, N'[ADM_VALIDACION] Revisa las fechas o la página solicitada.', 1;
        DECLARE @Filtro NVARCHAR(405) = N'%' + REPLACE(REPLACE(REPLACE(REPLACE(TRIM(@Busqueda), N'~', N'~~'), N'%', N'~%'), N'_', N'~_'), N'[', N'~[') + N'%';
        SELECT evento.EventoId, evento.FechaRegistro, evento.Entidad, evento.Accion, evento.RegistroId,
            referencia.Referencia, CONCAT_WS(N' ', actor.Nombres, NULLIF(actor.Apellidos, N'')) AS Usuario
        INTO #Eventos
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
        WHERE evento.FechaRegistro >= @Desde AND evento.FechaRegistro < @HastaExclusiva
            AND (@ActorFiltro IS NULL OR actor.Id = @ActorFiltro OR CHARINDEX(@ActorFiltro, CONCAT_WS(N' ', actor.Nombres, actor.Apellidos, actor.Email)) > 0)
            AND (@Entidad IS NULL OR evento.Entidad = @Entidad)
            AND (@Accion IS NULL OR evento.Accion = @Accion)
            AND (@Filtro IS NULL OR referencia.Referencia LIKE @Filtro ESCAPE N'~'
                OR evento.RegistroId LIKE @Filtro ESCAPE N'~' OR evento.Motivo LIKE @Filtro ESCAPE N'~'
                OR CONCAT_WS(N' ', actor.Nombres, actor.Apellidos, actor.Email) LIKE @Filtro ESCAPE N'~');
        SELECT (SELECT EventoId, FechaRegistro, Entidad, Accion, RegistroId, Referencia, Usuario
            FROM #Eventos ORDER BY FechaRegistro DESC, EventoId DESC
            OFFSET (CONVERT(BIGINT, @Pagina) - 1) * 20 ROWS FETCH NEXT 20 ROWS ONLY FOR JSON PATH) AS Datos;
        SELECT COUNT_BIG(1) AS Total FROM #Eventos;
        DROP TABLE #Eventos;
        SELECT (SELECT evento.Entidad, evento.Accion
            FROM dbo.EventoAuditoria AS evento
            WHERE evento.FechaRegistro >= @Desde AND evento.FechaRegistro < @HastaExclusiva
            GROUP BY evento.Entidad, evento.Accion ORDER BY evento.Entidad, evento.Accion FOR JSON PATH) AS Opciones;
    END TRY
    BEGIN CATCH
        IF OBJECT_ID(N'tempdb..#Eventos') IS NOT NULL DROP TABLE #Eventos;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
