-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Facturas y boletas emitidas de un cliente que pueden modificarse con una nota de crédito, con su saldo no acreditado.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Comprobante_Referencias
    @UsuarioId NVARCHAR(128), @ClienteId BIGINT
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'COMPROBANTES.CONSULTAR') = 0 THROW 54200, N'[ADM_PERMISO] No tiene permiso para consultar comprobantes.', 1;
        SELECT TOP (100) comprobante.ComprobanteId AS Id, comprobante.TipoComprobante, comprobante.Serie, comprobante.Numero, comprobante.FechaEmision,
            comprobante.Moneda, comprobante.Total, comprobante.Total - COALESCE(notas.Acreditado, 0) AS Saldo
        FROM dbo.Comprobante AS comprobante
        OUTER APPLY (SELECT SUM(nota.Total) AS Acreditado FROM dbo.Comprobante AS nota
            WHERE nota.ReferenciaComprobanteId = comprobante.ComprobanteId AND nota.TipoComprobante = '07' AND nota.Estado NOT IN (N'BORRADOR', N'RECHAZADO', N'ANULADO')) AS notas
        WHERE comprobante.ClienteId = @ClienteId AND comprobante.TipoComprobante IN ('01', '03') AND comprobante.Estado IN (N'EMITIDO', N'ACEPTADO', N'OBSERVADO')
            AND comprobante.Total - COALESCE(notas.Acreditado, 0) > 0
        ORDER BY comprobante.FechaEmision DESC, comprobante.ComprobanteId DESC;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
