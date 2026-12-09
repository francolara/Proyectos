-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Listado paginado de productos y servicios con unidad, precio y detracción.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_MantProductoServicio_Listar
    @UsuarioId NVARCHAR(128), @Pagina INT = 1, @Busqueda NVARCHAR(200) = NULL,
    @PadreId BIGINT = NULL, @SoloActivos BIT = 0
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'PRODUCTOS.CONSULTAR') = 0
            THROW 51200, N'[ADM_PERMISO] No tiene permiso para consultar productos y servicios.', 1;
        IF @Pagina < 1 OR @Pagina > 100000000 THROW 51201, N'[ADM_VALIDACION] Página no válida.', 1;
        DECLARE @Patron NVARCHAR(410) = NULL;
        SET @Busqueda = NULLIF(LTRIM(RTRIM(@Busqueda)), N'');
        IF @Busqueda IS NOT NULL SET @Patron = N'%' + REPLACE(REPLACE(REPLACE(REPLACE(@Busqueda, N'~', N'~~'), N'%', N'~%'), N'_', N'~_'), N'[', N'~[') + N'%';
        SELECT m.ProductoId AS Id, m.Codigo, m.Descripcion,
            CASE WHEN m.Activo = 1 THEN N'ACTIVO' ELSE N'INACTIVO' END AS Estado,
            CONCAT(CASE m.Tipo WHEN N'BIEN' THEN N'Bien' ELSE N'Servicio' END, N' · ', m.UnidadMedida,
                CASE m.Modalidad WHEN N'HORA' THEN N' · Por hora' WHEN N'MENSUAL' THEN N' · Mensual' ELSE N'' END) AS Informacion,
            m.FechaRegistro, creador.Nombres AS UsuarioRegistro, m.FechaActualizacion, editor.Nombres AS UsuarioActualizacion,
            CONCAT(CASE WHEN m.PrecioReferencial IS NULL THEN N'Sin precio' ELSE CONCAT(moneda.Simbolo, N' ', FORMAT(m.PrecioReferencial, N'#,0.00'),
                CASE WHEN m.PrecioIncluyeIGV = 1 THEN N' inc. IGV' ELSE N' + IGV' END) END,
                CASE WHEN m.AfectoDetraccion = 1 THEN CONCAT(N' · Detracción ', m.CodigoDetraccion, N' (', FORMAT(detraccion.Porcentaje, N'0.##'), N' %)') ELSE N'' END) AS Detalle
        INTO #Pagina
        FROM dbo.ProductoServicio AS m
        INNER JOIN dbo.Moneda AS moneda ON moneda.Codigo = m.Moneda
        INNER JOIN dbo.AspNetUsers AS creador ON creador.Id = m.UsuarioRegistro
        LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id = m.UsuarioActualizacion
        LEFT JOIN dbo.CatSunatDetraccion AS detraccion ON detraccion.Codigo = m.CodigoDetraccion
        WHERE (@Patron IS NULL OR m.Codigo LIKE @Patron ESCAPE N'~' OR m.Descripcion LIKE @Patron ESCAPE N'~')
            AND (@SoloActivos = 0 OR m.Activo = 1);
        SELECT p.Id, p.Codigo, p.Descripcion, p.Estado, p.Informacion, p.FechaRegistro, p.UsuarioRegistro, p.FechaActualizacion,
            p.UsuarioActualizacion, p.Detalle, CONVERT(NVARCHAR(40), NULL) AS ClienteCodigo, CONVERT(NVARCHAR(300), NULL) AS ClienteNombre
        FROM #Pagina AS p ORDER BY p.Descripcion, p.Id
        OFFSET (CONVERT(BIGINT, @Pagina) - 1) * 20 ROWS FETCH NEXT 20 ROWS ONLY;
        SELECT COUNT_BIG(1) AS Total FROM #Pagina AS p;
        DROP TABLE #Pagina;
    END TRY
    BEGIN CATCH
        IF OBJECT_ID(N'tempdb..#Pagina') IS NOT NULL DROP TABLE #Pagina;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
