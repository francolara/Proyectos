-- Firma: FRANCO LARA | Create date: 02/12/2026 | Conserva el desembolso neto del lote y el importe aplicado a cada factura.
USE [SistemaWebHYT];
GO
IF COL_LENGTH(N'dbo.FactoringFacturaHYT',N'ImporteAplicado') IS NULL
    ALTER TABLE dbo.FactoringFacturaHYT ADD ImporteAplicado DECIMAL(18,2) NULL
        CONSTRAINT CK_FactoringFacturaHYT_ImporteAplicado CHECK (ImporteAplicado>=0);
GO
IF COL_LENGTH(N'dbo.FactoringLoteHYT',N'ImporteDesembolsado') IS NULL
    ALTER TABLE dbo.FactoringLoteHYT ADD ImporteDesembolsado DECIMAL(18,2) NULL
        CONSTRAINT CK_FactoringLoteHYT_ImporteDesembolsado CHECK (ImporteDesembolsado>0);
GO