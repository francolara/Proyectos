-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Listado paginado de contactos, opcionalmente por cliente.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_MantContactoCliente_Listar
    @UsuarioId NVARCHAR(128), @Pagina INT = 1, @Busqueda NVARCHAR(200) = NULL,
    @PadreId BIGINT = NULL, @SoloActivos BIT = 0
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'CONTACTOS.CONSULTAR') = 0
            THROW 51200, N'[ADM_PERMISO] No tiene permiso para consultar contactos.', 1;
        IF @Pagina < 1 OR @Pagina > 100000000 THROW 51201, N'[ADM_VALIDACION] Página no válida.', 1;
        DECLARE @Patron NVARCHAR(410) = NULL;
        SET @Busqueda = NULLIF(LTRIM(RTRIM(@Busqueda)), N'');
        IF @Busqueda IS NOT NULL SET @Patron = N'%' + REPLACE(REPLACE(REPLACE(REPLACE(@Busqueda, N'~', N'~~'), N'%', N'~%'), N'_', N'~_'), N'[', N'~[') + N'%';
        SELECT m.ContactoId AS Id, CONCAT(N'CON-', RIGHT(CONCAT(N'00000', m.ContactoId), CASE WHEN m.ContactoId > 99999 THEN LEN(CONVERT(NVARCHAR(20), m.ContactoId)) ELSE 5 END)) AS Codigo,
            m.Nombre AS Descripcion, CASE WHEN m.Activo = 1 THEN N'ACTIVO' ELSE N'INACTIVO' END AS Estado,
            NULLIF(CONCAT_WS(N' · ', m.Cargo, m.Correo, m.Telefono), N'') AS Informacion,
            m.FechaRegistro, creador.Nombres AS UsuarioRegistro, m.FechaActualizacion, editor.Nombres AS UsuarioActualizacion,
            NULLIF(CONCAT_WS(N' · ', CASE WHEN m.Principal = 1 THEN N'Principal' END, CASE WHEN m.RecibeCotizaciones = 1 THEN N'Cotizaciones' END,
                CASE WHEN m.RecibeComprobantes = 1 THEN N'Comprobantes' END), N'') AS Detalle,
            cliente.Codigo AS ClienteCodigo,
            CASE WHEN cliente.TipoEntidad = N'NATURAL' THEN CONCAT_WS(N' ', cliente.Nombres, cliente.Apellidos) ELSE cliente.RazonSocial END AS ClienteNombre
        INTO #Pagina
        FROM dbo.ContactoCliente AS m
        INNER JOIN dbo.Cliente AS cliente ON cliente.ClienteId = m.ClienteId
        INNER JOIN dbo.AspNetUsers AS creador ON creador.Id = m.UsuarioRegistro
        LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id = m.UsuarioActualizacion
        WHERE (@PadreId IS NULL OR m.ClienteId = @PadreId) AND (@SoloActivos = 0 OR m.Activo = 1)
            AND (@Patron IS NULL OR m.Nombre LIKE @Patron ESCAPE N'~' OR m.Correo LIKE @Patron ESCAPE N'~' OR m.Cargo LIKE @Patron ESCAPE N'~'
                OR cliente.Codigo LIKE @Patron ESCAPE N'~' OR cliente.NumeroIdentificacion LIKE @Patron ESCAPE N'~'
                OR CASE WHEN cliente.TipoEntidad = N'NATURAL' THEN CONCAT_WS(N' ', cliente.Nombres, cliente.Apellidos) ELSE cliente.RazonSocial END LIKE @Patron ESCAPE N'~');
        SELECT p.Id, p.Codigo, p.Descripcion, p.Estado, p.Informacion, p.FechaRegistro, p.UsuarioRegistro, p.FechaActualizacion,
            p.UsuarioActualizacion, p.Detalle, p.ClienteCodigo, p.ClienteNombre
        FROM #Pagina AS p ORDER BY p.ClienteNombre, p.Descripcion, p.Id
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
