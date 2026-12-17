-- Firma: FRANCO LARA | Create date: 12/12/2026 | Devuelve el FICO de la tienda en las opciones y la selección aplicada.
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Consulta opciones para los filtros de expedientes y resuelve los nombres para pantalla e impresión.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_FiltroClienteTienda_Consultar
    @UsuarioId NVARCHAR(128),
    @Pagina INT=1,
    @Busqueda NVARCHAR(200)=NULL,
    @ClienteId BIGINT=NULL,
    @TiendaId BIGINT=NULL,
    @Resolver BIT=0
AS
BEGIN
    SET NOCOUNT ON;

    BEGIN TRY
        IF NOT EXISTS
        (
            SELECT 1
            FROM dbo.AspNetUsers AS usuario
            INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1
              AND permiso.CodigoPermiso IN (N'PRESUPUESTOS.CONSULTAR',N'OC_CLIENTE.CONSULTAR',N'GUIAS.CONSULTAR')
        )
            THROW 51400,N'[HYT_PERMISO] No tiene permiso para consultar el selector de expedientes.',1;

        IF @Pagina NOT BETWEEN 1 AND 100000000 OR @ClienteId<=0 OR @TiendaId<=0
            OR (@TiendaId IS NOT NULL AND @ClienteId IS NULL)
            THROW 51407,N'[HYT_VALIDACION] Revisa el cliente, la tienda y la página.',1;

        IF @Resolver=1
        BEGIN
            SELECT cliente.Codigo,
                CASE WHEN cliente.TipoEntidad=N'NATURAL' THEN CONCAT(cliente.Nombres,N' ',cliente.Apellidos) ELSE cliente.RazonSocial END AS ClienteNombre,
                tienda.Codigo AS TiendaCodigo,tienda.Nombre AS TiendaNombre,tienda.CentroSAPFICO AS TiendaCentroSAPFICO
            FROM dbo.Cliente AS cliente
            LEFT JOIN dbo.Tienda AS tienda ON tienda.ClienteId=cliente.ClienteId AND tienda.TiendaId=@TiendaId
            WHERE cliente.ClienteId=@ClienteId AND (@TiendaId IS NULL OR tienda.TiendaId IS NOT NULL);
            RETURN;
        END;

        DECLARE @Patron NVARCHAR(410)=NULLIF(TRIM(@Busqueda),N'');
        IF @Patron IS NOT NULL
            SET @Patron=N'%'+REPLACE(REPLACE(REPLACE(REPLACE(@Patron,N'~',N'~~'),N'%',N'~%'),N'_',N'~_'),N'[',N'~[')+N'%';

        CREATE TABLE #Opciones (Id BIGINT NOT NULL,Codigo NVARCHAR(50) NOT NULL,Nombre NVARCHAR(301) NOT NULL,Fico NVARCHAR(50) NULL);
        IF @ClienteId IS NULL
        BEGIN
            INSERT INTO #Opciones (Id,Codigo,Nombre)
            SELECT cliente.ClienteId,cliente.Codigo,nombre.Valor
            FROM dbo.Cliente AS cliente
            CROSS APPLY (VALUES (CASE WHEN cliente.TipoEntidad=N'NATURAL' THEN CONCAT(cliente.Nombres,N' ',cliente.Apellidos) ELSE cliente.RazonSocial END)) AS nombre(Valor)
            WHERE @Patron IS NULL OR cliente.Codigo LIKE @Patron ESCAPE N'~'
                OR cliente.NumeroIdentificacion LIKE @Patron ESCAPE N'~' OR nombre.Valor LIKE @Patron ESCAPE N'~';
        END
        ELSE
        BEGIN
            INSERT INTO #Opciones (Id,Codigo,Nombre,Fico)
            SELECT tienda.TiendaId,tienda.Codigo,tienda.Nombre,tienda.CentroSAPFICO
            FROM dbo.Tienda AS tienda
            WHERE tienda.ClienteId=@ClienteId
              AND (@Patron IS NULL OR tienda.Codigo LIKE @Patron ESCAPE N'~'
                   OR tienda.Nombre LIKE @Patron ESCAPE N'~' OR tienda.CentroSAPFICO LIKE @Patron ESCAPE N'~');
        END;

        SELECT opcion.Id,opcion.Codigo,opcion.Nombre,opcion.Fico
        FROM #Opciones AS opcion
        ORDER BY opcion.Nombre,opcion.Codigo,opcion.Id
        OFFSET (CONVERT(BIGINT,@Pagina)-1)*20 ROWS FETCH NEXT 20 ROWS ONLY;
        SELECT COUNT_BIG(1) AS Total FROM #Opciones AS opcion;
        DROP TABLE #Opciones;
    END TRY
    BEGIN CATCH
        IF OBJECT_ID(N'tempdb..#Opciones') IS NOT NULL DROP TABLE #Opciones;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO
