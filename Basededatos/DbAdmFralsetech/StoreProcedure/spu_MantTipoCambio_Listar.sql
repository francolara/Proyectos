-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Listado paginado del tipo de cambio diario (más reciente primero).
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_MantTipoCambio_Listar
    @UsuarioId NVARCHAR(128), @Pagina INT = 1, @Busqueda NVARCHAR(200) = NULL,
    @PadreId BIGINT = NULL, @SoloActivos BIT = 0
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'TIPO_CAMBIO.CONSULTAR') = 0
            THROW 51200, N'[ADM_PERMISO] No tiene permiso para consultar el tipo de cambio.', 1;
        IF @Pagina < 1 OR @Pagina > 100000000 THROW 51201, N'[ADM_VALIDACION] Página no válida.', 1;
        SET @Busqueda = NULLIF(LTRIM(RTRIM(@Busqueda)), N'');
        DECLARE @Fecha DATE = COALESCE(TRY_CONVERT(DATE, @Busqueda, 103), TRY_CONVERT(DATE, @Busqueda, 23));
        IF @Busqueda IS NOT NULL AND @Fecha IS NULL THROW 51201, N'[ADM_VALIDACION] Busca por fecha (dd/mm/aaaa).', 1;
        SELECT m.TipoCambioId AS Id, CONVERT(NVARCHAR(10), m.Fecha, 103) AS Codigo, FORMAT(m.Compra, N'0.0000') AS Descripcion,
            N'REGISTRADO' AS Estado, FORMAT(m.Venta, N'0.0000') AS Informacion, m.Fecha,
            m.FechaRegistro, creador.Nombres AS UsuarioRegistro, m.FechaActualizacion, editor.Nombres AS UsuarioActualizacion,
            m.Fuente AS Detalle
        INTO #Pagina
        FROM dbo.TipoCambio AS m
        INNER JOIN dbo.AspNetUsers AS creador ON creador.Id = m.UsuarioRegistro
        LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id = m.UsuarioActualizacion
        WHERE @Fecha IS NULL OR m.Fecha = @Fecha;
        SELECT p.Id, p.Codigo, p.Descripcion, p.Estado, p.Informacion, p.FechaRegistro, p.UsuarioRegistro, p.FechaActualizacion,
            p.UsuarioActualizacion, p.Detalle, CONVERT(NVARCHAR(40), NULL) AS ClienteCodigo, CONVERT(NVARCHAR(300), NULL) AS ClienteNombre
        FROM #Pagina AS p ORDER BY p.Fecha DESC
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
