-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Configuración vigente del correlativo de cotizaciones.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_CotizacionCorrelativo_Obtener
    @UsuarioId NVARCHAR(128)
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'CONFIGURACION.CONSULTAR') = 0
            THROW 51300, N'[ADM_PERMISO] No tiene permiso para consultar la configuración.', 1;
        SELECT (SELECT correlativo.Prefijo, correlativo.IncluyeAnio, correlativo.ReiniciaAnual, correlativo.Digitos, correlativo.Anio,
                correlativo.Ultimo, correlativo.FechaActualizacion, editor.Nombres AS UsuarioActualizacion, correlativo.VersionFila
            FROM dbo.CotizacionCorrelativo AS correlativo
            LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id = correlativo.UsuarioActualizacion
            WHERE correlativo.Id = 1
            FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES) AS Datos;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
