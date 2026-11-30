-- Firma: FRANCO LARA | Create date: 30/11/2026 | Conserva el banco y CCI CTS al confirmar el pago.
USE [SistemaWebHYT];
GO
IF COL_LENGTH(N'dbo.PlanPagoDetalleHYT',N'BancoCts') IS NULL
    ALTER TABLE dbo.PlanPagoDetalleHYT ADD BancoCts NVARCHAR(80) NULL, CciCts VARCHAR(20) NULL;
GO
