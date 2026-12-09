-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Guarda el XML firmado de un resumen diario o comunicación de baja mientras no tenga ticket de SUNAT.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Sunat_ResumenGuardarXml
    @UsuarioId NVARCHAR(128), @Id BIGINT, @XmlFirmado NVARCHAR(MAX)
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'COMPROBANTES.EMITIR') = 0 THROW 54000, N'[ADM_PERMISO] No tiene permiso para firmar resúmenes.', 1;
        IF NULLIF(@XmlFirmado, N'') IS NULL THROW 54001, N'[ADM_VALIDACION] El XML firmado está vacío.', 1;
        UPDATE dbo.ResumenSunat SET XmlFirmado = @XmlFirmado, FechaActualizacion = SYSUTCDATETIME()
        WHERE ResumenSunatId = @Id AND Estado = N'GENERADO' AND Ticket IS NULL;
        IF @@ROWCOUNT = 0 THROW 54002, N'[ADM_VALIDACION] El resumen ya fue enviado a SUNAT.', 1;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
