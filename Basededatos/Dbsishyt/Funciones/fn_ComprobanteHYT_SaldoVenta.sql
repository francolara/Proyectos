-- Firma: FRANCO LARA | Create date: 02/12/2026 | Descuenta cobros directos y distingue lo aplicado por factoring.
-- Firma: FRANCO LARA | Create date: 14/11/2026 | Calcula el saldo de ventas aplicando NC registradas y cierres de factoring.
USE [SistemaWebHYT];
GO
CREATE OR ALTER FUNCTION dbo.fn_ComprobanteHYT_SaldoVenta(@ComprobanteId BIGINT)
RETURNS TABLE
AS
RETURN
(
    SELECT lote.LoteId, lote.FechaDesembolso, lote.Estado AS EstadoFactoring,
        credito.ImporteAplicado,
        CONVERT(DECIMAL(18,2), cobros.Importe) AS CobradoDirecto,
        CONVERT(DECIMAL(18,2), CASE WHEN lote.Estado=N'CERRADO' THEN COALESCE(vinculo.ImporteAplicado,CASE WHEN saldo.Importe>0 THEN saldo.Importe ELSE 0 END) ELSE 0 END) AS AplicadoFactoring,
        cobros.Medios, cobros.MedioUnico,
        CONVERT(DECIMAL(18,2), CASE
            WHEN documento.Tipo='07' OR lote.Estado=N'CERRADO' OR saldo.Importe<=0 THEN 0
            ELSE saldo.Importe
        END) AS SaldoPendiente
    FROM dbo.ComprobanteHYT AS documento
    LEFT JOIN dbo.FactoringFacturaHYT AS vinculo ON vinculo.ComprobanteId=documento.ComprobanteId
    LEFT JOIN dbo.FactoringLoteHYT AS lote ON lote.LoteId=vinculo.LoteId
    OUTER APPLY
    (
        SELECT CONVERT(DECIMAL(33,2), COALESCE(SUM(nota.Importe),0)) AS ImporteAplicado
        FROM dbo.ComprobanteHYT AS nota
        WHERE documento.Tipo IN ('01','03') AND documento.Serie IS NOT NULL AND documento.Numero IS NOT NULL
            AND nota.EsVenta=1 AND nota.Tipo='07' AND nota.Serie IS NOT NULL AND nota.Numero IS NOT NULL
            AND nota.EstadoSunat NOT IN (N'RECHAZADO',N'ANULADO',N'BAJA')
            AND nota.RucHYT=documento.RucHYT AND nota.ClienteId=documento.ClienteId AND nota.Moneda=documento.Moneda
            AND LTRIM(RTRIM(nota.ReferenciaNota))=CONCAT(documento.Serie,N'-',documento.Numero)
    ) AS credito
    OUTER APPLY
    (
        SELECT COALESCE(SUM(aplicacion.Importe),0) AS Importe, COUNT(DISTINCT operacion.Medio) AS Medios, MIN(operacion.Medio) AS MedioUnico
        FROM dbo.CobranzaAplicacionHYT AS aplicacion
        INNER JOIN dbo.CobranzaOperacionHYT AS operacion ON operacion.CobranzaId=aplicacion.CobranzaId
        WHERE aplicacion.ComprobanteId=documento.ComprobanteId
    ) AS cobros
    CROSS APPLY (VALUES (documento.Importe-documento.DetraccionDocumento-credito.ImporteAplicado-cobros.Importe)) AS saldo(Importe)
    WHERE documento.ComprobanteId=@ComprobanteId AND documento.EsVenta=1
);
GO
