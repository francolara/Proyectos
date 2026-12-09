-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Listado paginado de comprobantes con búsqueda, filtros de tipo, estado y fechas, y KPI por estado.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Comprobante_Listar
    @UsuarioId NVARCHAR(128), @Pagina INT = 1, @Busqueda NVARCHAR(200) = NULL, @Tipo CHAR(2) = NULL, @Estado NVARCHAR(16) = NULL,
    @Desde DATE = NULL, @Hasta DATE = NULL
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'COMPROBANTES.CONSULTAR') = 0
            THROW 53200, N'[ADM_PERMISO] No tiene permiso para consultar comprobantes.', 1;
        IF @Pagina < 1 OR @Pagina > 100000000 THROW 53201, N'[ADM_VALIDACION] Página no válida.', 1;
        DECLARE @Patron NVARCHAR(410) = NULL;
        SET @Busqueda = NULLIF(LTRIM(RTRIM(@Busqueda)), N'');
        IF @Busqueda IS NOT NULL SET @Patron = N'%' + REPLACE(REPLACE(REPLACE(REPLACE(@Busqueda, N'~', N'~~'), N'%', N'~%'), N'_', N'~_'), N'[', N'~[') + N'%';
        SELECT c.ComprobanteId AS Id, c.TipoComprobante, c.Serie, c.Numero, c.FechaEmision, c.ClienteNumeroDocumento, c.ClienteNombre, c.Moneda, moneda.Simbolo,
            c.Total, c.Estado, c.EstadoSunat, c.FechaRegistro, creador.Nombres AS UsuarioRegistro, c.FechaActualizacion, editor.Nombres AS UsuarioActualizacion
        INTO #Lista
        FROM dbo.Comprobante AS c
        INNER JOIN dbo.Moneda AS moneda ON moneda.Codigo = c.Moneda
        INNER JOIN dbo.AspNetUsers AS creador ON creador.Id = c.UsuarioRegistro
        LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id = c.UsuarioActualizacion
        WHERE (@Tipo IS NULL OR c.TipoComprobante = @Tipo) AND (@Desde IS NULL OR c.FechaEmision >= @Desde) AND (@Hasta IS NULL OR c.FechaEmision <= @Hasta)
            AND (@Patron IS NULL OR CONCAT(c.Serie, N'-', c.Numero) LIKE @Patron ESCAPE N'~' OR c.ClienteNombre LIKE @Patron ESCAPE N'~'
                OR c.ClienteNumeroDocumento LIKE @Patron ESCAPE N'~' OR c.OrdenCompra LIKE @Patron ESCAPE N'~');
        SELECT l.Id, l.TipoComprobante, l.Serie, l.Numero, l.FechaEmision, l.ClienteNumeroDocumento, l.ClienteNombre, l.Moneda, l.Simbolo, l.Total, l.Estado,
            l.EstadoSunat, l.FechaRegistro, l.UsuarioRegistro, l.FechaActualizacion, l.UsuarioActualizacion
        FROM #Lista AS l WHERE @Estado IS NULL OR l.Estado = @Estado
        ORDER BY CASE WHEN l.Numero IS NULL THEN 0 ELSE 1 END, l.FechaEmision DESC, l.Id DESC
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
