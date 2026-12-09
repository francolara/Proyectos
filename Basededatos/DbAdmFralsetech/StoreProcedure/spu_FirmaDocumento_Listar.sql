-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Firmas disponibles para cotizaciones.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_FirmaDocumento_Listar @UsuarioId NVARCHAR(128)
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId,N'CONFIGURACION.CONSULTAR')=0
            THROW 51300,N'[ADM_PERMISO] No tiene permiso para consultar las firmas.',1;
        SELECT COALESCE((SELECT firma.FirmaId,firma.Nombre,firma.ArchivoJson,firma.Predeterminada,firma.Activo
            FROM dbo.FirmaDocumento AS firma ORDER BY firma.Predeterminada DESC,firma.Nombre FOR JSON PATH),N'[]') AS Datos;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR(@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
