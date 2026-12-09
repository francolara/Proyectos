-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Listado paginado de clientes con documento y dirección.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_MantCliente_Listar
    @UsuarioId NVARCHAR(128), @Pagina INT = 1, @Busqueda NVARCHAR(200) = NULL,
    @PadreId BIGINT = NULL, @SoloActivos BIT = 0
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'CLIENTES.CONSULTAR') = 0
            THROW 51200, N'[ADM_PERMISO] No tiene permiso para consultar clientes.', 1;
        IF @Pagina < 1 OR @Pagina > 100000000 THROW 51201, N'[ADM_VALIDACION] Página no válida.', 1;
        DECLARE @Patron NVARCHAR(410) = NULL;
        SET @Busqueda = NULLIF(LTRIM(RTRIM(@Busqueda)), N'');
        IF @Busqueda IS NOT NULL SET @Patron = N'%' + REPLACE(REPLACE(REPLACE(REPLACE(@Busqueda, N'~', N'~~'), N'%', N'~%'), N'_', N'~_'), N'[', N'~[') + N'%';
        SELECT m.ClienteId AS Id, m.Codigo,
            CASE WHEN m.TipoEntidad = N'NATURAL' THEN CONCAT_WS(N' ', m.Nombres, m.Apellidos) ELSE m.RazonSocial END AS Descripcion,
            CASE WHEN m.Activo = 1 THEN N'ACTIVO' ELSE N'INACTIVO' END AS Estado,
            CONCAT_WS(N' ', tipo.Abreviatura, m.NumeroIdentificacion) AS Informacion,
            m.FechaRegistro, creador.Nombres AS UsuarioRegistro, m.FechaActualizacion, editor.Nombres AS UsuarioActualizacion,
            NULLIF(CONCAT_WS(N' / ', NULLIF(m.DireccionFiscal, N''), ubicacion.Texto), N'') AS Detalle
        INTO #Pagina
        FROM dbo.Cliente AS m
        INNER JOIN dbo.CatSunatTipoDocIdentidad AS tipo ON tipo.Codigo = m.TipoIdentificacion
        INNER JOIN dbo.AspNetUsers AS creador ON creador.Id = m.UsuarioRegistro
        LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id = m.UsuarioActualizacion
        OUTER APPLY (SELECT CONCAT_WS(N' / ', departamento.Nombre, provincia.Nombre, distrito.Nombre) AS Texto
            FROM dbo.UbigeoDistritos AS distrito
            INNER JOIN dbo.UbigeoProvincias AS provincia ON provincia.CodigoProvincia = distrito.CodigoProvincia
            INNER JOIN dbo.UbigeoDepartamentos AS departamento ON departamento.CodigoDepartamento = distrito.CodigoDepartamento
            WHERE distrito.CodigoUbigeo = m.CodigoUbigeo) AS ubicacion
        WHERE (@Patron IS NULL OR m.Codigo LIKE @Patron ESCAPE N'~' OR m.NumeroIdentificacion LIKE @Patron ESCAPE N'~'
                OR m.NombreComercial LIKE @Patron ESCAPE N'~'
                OR CASE WHEN m.TipoEntidad = N'NATURAL' THEN CONCAT_WS(N' ', m.Nombres, m.Apellidos) ELSE m.RazonSocial END LIKE @Patron ESCAPE N'~')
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
