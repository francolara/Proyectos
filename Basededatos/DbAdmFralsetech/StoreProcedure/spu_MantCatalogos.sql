-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Catálogos para formularios: monedas, ubigeo, documentos de identidad, detracciones, unidades y afectación IGV.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_MantCatalogos
    @UsuarioId NVARCHAR(128)
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario WHERE usuario.Id = @UsuarioId AND usuario.Activo = 1)
            THROW 51200, N'[ADM_PERMISO] El usuario no está habilitado.', 1;
        SELECT moneda.Codigo, CONCAT(moneda.Nombre, N' (', moneda.Simbolo, N')') AS Nombre, CONVERT(DECIMAL(9,4), NULL) AS Valor
        FROM dbo.Moneda AS moneda ORDER BY CASE moneda.Codigo WHEN N'PEN' THEN 0 ELSE 1 END, moneda.Codigo;
        SELECT CONVERT(NVARCHAR(10), d.CodigoDepartamento) AS Codigo, d.Nombre, CONVERT(DECIMAL(9,4), NULL) AS Valor
        FROM dbo.UbigeoDepartamentos AS d WHERE d.Activo = 1 ORDER BY d.Nombre;
        SELECT CONVERT(NVARCHAR(10), p.CodigoProvincia) AS Codigo, p.Nombre, CONVERT(DECIMAL(9,4), NULL) AS Valor
        FROM dbo.UbigeoProvincias AS p WHERE p.Activo = 1 ORDER BY p.Nombre;
        SELECT CONVERT(NVARCHAR(10), d.CodigoUbigeo) AS Codigo, d.Nombre, CONVERT(DECIMAL(9,4), NULL) AS Valor
        FROM dbo.UbigeoDistritos AS d WHERE d.Activo = 1 ORDER BY d.Nombre;
        SELECT CONVERT(NVARCHAR(10), tipo.Codigo) AS Codigo, CONCAT(tipo.Abreviatura, N' · ', tipo.Descripcion) AS Nombre, CONVERT(DECIMAL(9,4), NULL) AS Valor
        FROM dbo.CatSunatTipoDocIdentidad AS tipo WHERE tipo.Activo = 1 ORDER BY tipo.Orden;
        SELECT CONVERT(NVARCHAR(10), detraccion.Codigo) AS Codigo, CONCAT(detraccion.Codigo, N' · ', detraccion.Descripcion, N' (', FORMAT(detraccion.Porcentaje, N'0.##'), N' %)') AS Nombre,
            CONVERT(DECIMAL(9,4), detraccion.Porcentaje) AS Valor
        FROM dbo.CatSunatDetraccion AS detraccion WHERE detraccion.Activo = 1 ORDER BY detraccion.Codigo;
        SELECT CONVERT(NVARCHAR(10), unidad.Codigo) AS Codigo, CONCAT(unidad.Codigo, N' · ', unidad.Descripcion) AS Nombre, CONVERT(DECIMAL(9,4), NULL) AS Valor
        FROM dbo.CatSunatUnidadMedida AS unidad WHERE unidad.Activo = 1 ORDER BY unidad.Descripcion;
        SELECT CONVERT(NVARCHAR(10), afectacion.Codigo) AS Codigo, CONCAT(afectacion.Codigo, N' · ', afectacion.Descripcion) AS Nombre, CONVERT(DECIMAL(9,4), NULL) AS Valor
        FROM dbo.CatSunatAfectacionIGV AS afectacion WHERE afectacion.Activo = 1 AND afectacion.Onerosa = 1 ORDER BY afectacion.Codigo;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
