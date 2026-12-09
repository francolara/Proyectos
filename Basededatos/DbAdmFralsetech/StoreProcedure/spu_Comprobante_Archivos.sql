-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Archivos electrónicos de un comprobante o de un resumen: nombre SUNAT, XML firmado y CDR (constancia de recepción).
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Comprobante_Archivos
    @UsuarioId NVARCHAR(128), @Id BIGINT = NULL, @ResumenId BIGINT = NULL
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'COMPROBANTES.CONSULTAR') = 0 THROW 53500, N'[ADM_PERMISO] No tiene permiso para consultar comprobantes.', 1;
        IF @Id IS NOT NULL
            SELECT comprobante.NombreArchivo, comprobante.XmlFirmado, comprobante.CdrZip FROM dbo.Comprobante AS comprobante WHERE comprobante.ComprobanteId = @Id;
        ELSE
            SELECT CONCAT((SELECT empresa.Ruc FROM dbo.ConfiguracionEmpresa AS empresa WHERE empresa.Id = 1), N'-', resumen.Identificador) AS NombreArchivo,
                resumen.XmlFirmado, resumen.CdrZip
            FROM dbo.ResumenSunat AS resumen WHERE resumen.ResumenSunatId = @ResumenId;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
