-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Guarda el XML UBL firmado y su resumen (hash) de un comprobante emitido mientras no haya sido aceptado por SUNAT.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Comprobante_GuardarXml
    @UsuarioId NVARCHAR(128), @Id BIGINT, @HashFirma NVARCHAR(100), @XmlFirmado NVARCHAR(MAX)
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'COMPROBANTES.EMITIR') = 0 THROW 53400, N'[ADM_PERMISO] No tiene permiso para firmar comprobantes.', 1;
        IF NULLIF(@HashFirma, N'') IS NULL OR NULLIF(@XmlFirmado, N'') IS NULL THROW 53401, N'[ADM_VALIDACION] El XML firmado está vacío.', 1;
        UPDATE dbo.Comprobante SET HashFirma = @HashFirma, XmlFirmado = @XmlFirmado
        WHERE ComprobanteId = @Id AND Estado = N'EMITIDO' AND COALESCE(EstadoSunat, N'PENDIENTE') IN (N'PENDIENTE', N'ERROR');
        IF @@ROWCOUNT = 0 THROW 53402, N'[ADM_VALIDACION] El comprobante no admite un nuevo XML (no está emitido o ya fue enviado).', 1;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
