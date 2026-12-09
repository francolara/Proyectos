-- Firma: FRANCO LARA | Create date: 08/12/2026 | Devuelve la abreviatura de la unidad y el tipo de IGV de los precios para la ayuda de materiales.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Devuelve posicion y unidad de medida en el resultado paginado.
-- Firma: FRANCO LARA | Create date: 30/11/2026 | Devuelve el código SAP y las tarifas PEN y USD para el listado de Materiales y servicios.
-- Firma: FRANCO LARA | Create date: 17/11/2026 | Filtra materiales por estado y afectación a detracción en listado e impresión.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Lista ServicioMaterial, búsqueda SQL y página fija de veinte.
-- =============================================
-- Firma: FRANCO LARA | Create date: 05/11/2026 | Códigos automáticos inalterables y retiro de posición del maestro de materiales.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_MantServicioMaterial_Listar
    @UsuarioId NVARCHAR(128), @Pagina INT = 1, @Busqueda NVARCHAR(200) = NULL,
    @PadreId BIGINT = NULL, @SoloActivos BIT = 0,@Activo BIT=NULL,@AfectoDetraccion BIT=NULL
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF NOT EXISTS
        (
            SELECT 1 FROM dbo.AspNetUsers AS usuario
            INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId = usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId = rol.RoleId
            WHERE usuario.Id = @UsuarioId AND usuario.Activo = 1 AND permiso.CodigoPermiso = N'MATERIALES.CONSULTAR'
        ) THROW 51200, N'[HYT_PERMISO] No tiene permiso para esta operación.', 1;
        IF @Pagina < 1 OR @Pagina > 100000000 THROW 51201, N'[HYT_VALIDACION] Página no válida.', 1;
        DECLARE @Patron NVARCHAR(410) = NULL;
        SET @Busqueda = NULLIF(LTRIM(RTRIM(@Busqueda)), N'');
        IF @Busqueda IS NOT NULL SET @Patron = N'%' + REPLACE(REPLACE(REPLACE(REPLACE(@Busqueda,N'~',N'~~'),N'%',N'~%'),N'_',N'~_'),N'[',N'~[') + N'%';
        SELECT m.MaterialId AS Id, m.CodigoInterno AS Codigo, m.Descripcion AS Descripcion, CASE WHEN m.Activo = 1 THEN N'ACTIVO' ELSE N'INACTIVO' END AS Estado,
            (SELECT STRING_AGG(CONVERT(NVARCHAR(MAX), z.Descripcion), N', ') FROM dbo.MaterialZona AS mz INNER JOIN dbo.Zona AS z ON z.Id = mz.ZonaId WHERE mz.MaterialId = m.MaterialId) AS Informacion, m.FechaRegistro, creador.Nombres AS UsuarioRegistro,
            m.FechaActualizacion, editor.Nombres AS UsuarioActualizacion,
            CONVERT(BIT,CASE WHEN NULLIF(TRIM(m.CodigoDetraccion),N'') IS NULL THEN 0 ELSE 1 END) AS AfectoDetraccion, m.CodigoMaterialSAP, TRY_CONVERT(INT,m.Posicion) AS Posicion, unidad.Descripcion AS UnidadMedida, unidad.Codigo AS UnidadCodigo
        INTO #Pagina FROM dbo.ServicioMaterial AS m
        LEFT JOIN dbo.UnidadMedida AS unidad ON unidad.Id = m.UnidadMedidaId
        INNER JOIN dbo.AspNetUsers AS creador ON creador.Id = m.UsuarioRegistro
        LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id = m.UsuarioActualizacion
        WHERE (@Patron IS NULL OR m.CodigoInterno LIKE @Patron ESCAPE N'~' OR m.Descripcion LIKE @Patron ESCAPE N'~' OR m.CodigoMaterialSAP LIKE @Patron ESCAPE N'~') AND (@SoloActivos = 0 OR m.Activo = 1)
            AND (@Activo IS NULL OR m.Activo=@Activo)
            AND (@AfectoDetraccion IS NULL OR CONVERT(BIT,CASE WHEN NULLIF(TRIM(m.CodigoDetraccion),N'') IS NULL THEN 0 ELSE 1 END)=@AfectoDetraccion);
        WITH MaterialesPaginados AS
        (
            SELECT p.Id, p.Codigo, p.Descripcion, p.Estado, p.Informacion, p.FechaRegistro,
                p.UsuarioRegistro, p.FechaActualizacion, p.UsuarioActualizacion, p.AfectoDetraccion, p.CodigoMaterialSAP, p.Posicion, p.UnidadMedida, p.UnidadCodigo
            FROM #Pagina AS p
            ORDER BY p.Codigo, p.Id
            OFFSET (CONVERT(BIGINT,@Pagina)-1)*20 ROWS FETCH NEXT 20 ROWS ONLY
        )
        SELECT materialPaginado.Id, materialPaginado.Codigo, materialPaginado.Descripcion, materialPaginado.Estado, materialPaginado.Informacion, materialPaginado.FechaRegistro,
            materialPaginado.UsuarioRegistro, materialPaginado.FechaActualizacion, materialPaginado.UsuarioActualizacion, materialPaginado.AfectoDetraccion, materialPaginado.CodigoMaterialSAP,
            precio.PrecioPEN, precio.PrecioUSD, materialPaginado.Posicion, materialPaginado.UnidadMedida,
            materialPaginado.UnidadCodigo, precio.CodigoTipoIGV
        FROM MaterialesPaginados AS materialPaginado
        OUTER APPLY
        (
            SELECT TOP (1) partida.PrecioPEN, partida.PrecioUSD, partida.CodigoTipoIGV
            FROM dbo.TarifarioPartida AS partida
            INNER JOIN dbo.TarifarioVersion AS version ON version.VersionId = partida.VersionId
            INNER JOIN dbo.Tarifario AS tarifa ON tarifa.TarifarioId = version.TarifarioId
            WHERE partida.MaterialId = materialPaginado.Id
            ORDER BY tarifa.EsTarifarioMaterial DESC, partida.Activo DESC,
                CASE WHEN version.Estado = N'VIGENTE' THEN 0 ELSE 1 END,
                version.VigenciaDesde DESC, partida.PartidaId DESC
        ) AS precio
        ORDER BY materialPaginado.Codigo, materialPaginado.Id;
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
GO
