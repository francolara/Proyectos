-- Firma: FRANCO LARA | Create date: 02/12/2026 | Vincula una operacion de cobro con los importes de sus facturas.
USE [SistemaWebHYT];
GO
IF OBJECT_ID(N'dbo.CobranzaAplicacionHYT', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CobranzaAplicacionHYT
    (
        CobranzaId BIGINT NOT NULL REFERENCES dbo.CobranzaOperacionHYT(CobranzaId),
        ComprobanteId BIGINT NOT NULL REFERENCES dbo.ComprobanteHYT(ComprobanteId),
        Importe DECIMAL(18,2) NOT NULL CHECK (Importe>0),
        CONSTRAINT PK_CobranzaAplicacionHYT PRIMARY KEY (CobranzaId,ComprobanteId)
    );
    CREATE INDEX IX_CobranzaAplicacionHYT_Factura ON dbo.CobranzaAplicacionHYT(ComprobanteId) INCLUDE (Importe);
END;
GO