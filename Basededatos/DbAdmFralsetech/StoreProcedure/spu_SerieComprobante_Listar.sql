-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Series de comprobantes electrónicos.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_SerieComprobante_Listar @UsuarioId NVARCHAR(128)
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId,N'CONFIGURACION.CONSULTAR')=0
            THROW 51600,N'[ADM_PERMISO] No tiene permiso para consultar la configuración.',1;
        SELECT COALESCE((SELECT serie.Tipo,serie.Serie FROM dbo.SerieComprobante AS serie
            ORDER BY serie.Tipo,serie.Serie FOR JSON PATH),N'[]') AS Datos;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
