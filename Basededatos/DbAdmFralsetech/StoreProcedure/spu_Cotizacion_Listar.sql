-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Listado paginado de cotizaciones vigentes (última versión) con estado efectivo (vence al pasar su validez) y KPI por estado.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Cotizacion_Listar
    @UsuarioId NVARCHAR(128), @Pagina INT = 1, @Busqueda NVARCHAR(200) = NULL, @Estado NVARCHAR(12) = NULL, @ClienteId BIGINT = NULL
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'COTIZACIONES.CONSULTAR') = 0
            THROW 52000, N'[ADM_PERMISO] No tiene permiso para consultar cotizaciones.', 1;
        IF @Pagina < 1 OR @Pagina > 100000000 THROW 52001, N'[ADM_VALIDACION] Página no válida.', 1;
        DECLARE @Hoy DATE = CONVERT(DATE, SYSDATETIMEOFFSET() AT TIME ZONE N'SA Pacific Standard Time');
        DECLARE @Patron NVARCHAR(410) = NULL;
        SET @Busqueda = NULLIF(LTRIM(RTRIM(@Busqueda)), N'');
        IF @Busqueda IS NOT NULL SET @Patron = N'%' + REPLACE(REPLACE(REPLACE(REPLACE(@Busqueda, N'~', N'~~'), N'%', N'~%'), N'_', N'~_'), N'[', N'~[') + N'%';
        SELECT c.CotizacionId AS Id, c.Numero, c.Version, c.FechaEmision, DATEADD(DAY, c.ValidezDias, c.FechaEmision) AS FechaVencimiento,
            CASE WHEN c.Estado = N'ENVIADA' AND DATEADD(DAY, c.ValidezDias, c.FechaEmision) < @Hoy THEN N'VENCIDA' ELSE c.Estado END AS Estado,
            cliente.Codigo AS ClienteCodigo,
            CASE WHEN cliente.TipoEntidad = N'NATURAL' THEN CONCAT_WS(N' ', cliente.Nombres, cliente.Apellidos) ELSE cliente.RazonSocial END AS ClienteNombre,
            c.Asunto, c.Moneda, moneda.Simbolo, c.Total, c.FechaRegistro, creador.Nombres AS UsuarioRegistro, c.FechaActualizacion, editor.Nombres AS UsuarioActualizacion
        INTO #Lista
        FROM dbo.Cotizacion AS c
        INNER JOIN dbo.Cliente AS cliente ON cliente.ClienteId = c.ClienteId
        INNER JOIN dbo.Moneda AS moneda ON moneda.Codigo = c.Moneda
        INNER JOIN dbo.AspNetUsers AS creador ON creador.Id = c.UsuarioRegistro
        LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id = c.UsuarioActualizacion
        WHERE c.Vigente = 1 AND (@ClienteId IS NULL OR c.ClienteId = @ClienteId)
            AND (@Patron IS NULL OR c.Numero LIKE @Patron ESCAPE N'~' OR c.Asunto LIKE @Patron ESCAPE N'~' OR cliente.Codigo LIKE @Patron ESCAPE N'~'
                OR cliente.NumeroIdentificacion LIKE @Patron ESCAPE N'~'
                OR CASE WHEN cliente.TipoEntidad = N'NATURAL' THEN CONCAT_WS(N' ', cliente.Nombres, cliente.Apellidos) ELSE cliente.RazonSocial END LIKE @Patron ESCAPE N'~');
        SELECT l.Id, l.Numero, l.Version, l.FechaEmision, l.FechaVencimiento, l.Estado, l.ClienteCodigo, l.ClienteNombre, l.Asunto, l.Moneda, l.Simbolo,
            l.Total, l.FechaRegistro, l.UsuarioRegistro, l.FechaActualizacion, l.UsuarioActualizacion
        FROM #Lista AS l WHERE @Estado IS NULL OR l.Estado = @Estado
        ORDER BY l.FechaEmision DESC, l.Numero DESC
        OFFSET (CONVERT(BIGINT, @Pagina) - 1) * 20 ROWS FETCH NEXT 20 ROWS ONLY;
        SELECT COUNT_BIG(1) AS Total FROM #Lista AS l WHERE @Estado IS NULL OR l.Estado = @Estado;
        SELECT l.Estado, COUNT_BIG(1) AS Cantidad FROM #Lista AS l GROUP BY l.Estado;
        DROP TABLE #Lista;
    END TRY
    BEGIN CATCH
        IF OBJECT_ID(N'tempdb..#Lista') IS NOT NULL DROP TABLE #Lista;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
