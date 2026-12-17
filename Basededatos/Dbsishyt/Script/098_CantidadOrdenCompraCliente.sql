-- Firma: FRANCO LARA | Create date: 10/12/2026 | Incorpora la cantidad opcional de la OC sin rellenar registros históricos.
USE [SistemaWebHYT];
GO
SET NOCOUNT ON;

IF COL_LENGTH(N'dbo.OrdenCompraCliente', N'Cantidad') IS NULL
    ALTER TABLE dbo.OrdenCompraCliente ADD Cantidad DECIMAL(19,2) NULL;
GO
