-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Modificado:    FRANCO LARA - 08/12/2026: devuelve CuentasBancarias.
-- Description:   Parámetros para cotizar y facturar en una fecha: tasa de IGV, tipo de cambio (venta), datos del emisor,
--                valores por defecto de la cotización, series activas y catálogo de detracciones. Devuelve un JSON.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Comercial_Parametros
    @UsuarioId NVARCHAR(128), @Fecha DATE
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario WHERE usuario.Id = @UsuarioId AND usuario.Activo = 1)
            THROW 52100, N'[ADM_PERMISO] El usuario no está habilitado.', 1;
        IF dbo.fn_AdmPermiso(@UsuarioId, N'COTIZACIONES.CONSULTAR') = 0 AND dbo.fn_AdmPermiso(@UsuarioId, N'COMPROBANTES.CONSULTAR') = 0
            THROW 52100, N'[ADM_PERMISO] No tiene permiso para consultar parámetros comerciales.', 1;
        SELECT (SELECT
                (SELECT tasa.Valor FROM dbo.TasaIGV AS tasa WHERE tasa.FechaDesde <= @Fecha AND (tasa.FechaHasta IS NULL OR tasa.FechaHasta > @Fecha)) AS TasaIGV,
                (SELECT TOP (1) cambio.Venta FROM dbo.TipoCambio AS cambio WHERE cambio.Fecha <= @Fecha ORDER BY cambio.Fecha DESC) AS TipoCambio,
                (SELECT TOP (1) cambio.Fecha FROM dbo.TipoCambio AS cambio WHERE cambio.Fecha <= @Fecha ORDER BY cambio.Fecha DESC) AS FechaTipoCambio,
                empresa.Ruc, empresa.RazonSocial, empresa.NombreComercial, empresa.Direccion, empresa.CodigoUbigeo, empresa.CodigoEstablecimiento,
                empresa.Telefono, empresa.Correo, empresa.Web, empresa.SubtituloCotizacion, empresa.ConsideracionesCotizacion, empresa.ValidezCotizacionDias,
                empresa.NombreFirmante, empresa.CargoFirmante, empresa.FirmaDocumentoJson, empresa.CuentaDetraccion, empresa.AmbienteSunat, empresa.CuentasBancarias,
                distrito.Nombre AS Distrito, provincia.Nombre AS Provincia, departamento.Nombre AS Departamento,
                (SELECT serie.Tipo, serie.Serie FROM dbo.SerieComprobante AS serie WHERE serie.Activo = 1 ORDER BY serie.Tipo, serie.Serie FOR JSON PATH) AS Series,
                (SELECT detraccion.Codigo, detraccion.Descripcion, detraccion.Porcentaje, detraccion.MontoMinimo FROM dbo.CatSunatDetraccion AS detraccion
                    WHERE detraccion.Activo = 1 ORDER BY detraccion.Codigo FOR JSON PATH) AS Detracciones
            FROM dbo.ConfiguracionEmpresa AS empresa
            LEFT JOIN dbo.UbigeoDistritos AS distrito ON distrito.CodigoUbigeo = empresa.CodigoUbigeo
            LEFT JOIN dbo.UbigeoProvincias AS provincia ON provincia.CodigoProvincia = distrito.CodigoProvincia
            LEFT JOIN dbo.UbigeoDepartamentos AS departamento ON departamento.CodigoDepartamento = distrito.CodigoDepartamento
            WHERE empresa.Id = 1 FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES) AS Datos;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
