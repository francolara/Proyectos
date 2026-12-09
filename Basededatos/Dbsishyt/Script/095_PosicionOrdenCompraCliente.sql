-- Firma: FRANCO LARA | Create date: 08/12/2026 | Incorpora la posicion de OC a las instalaciones existentes sin modificar sus registros.
USE [SistemaWebHYT];
GO
SET NOCOUNT ON;

IF COL_LENGTH(N'dbo.OrdenCompraCliente', N'Posicion') IS NULL
    ALTER TABLE dbo.OrdenCompraCliente ADD Posicion NVARCHAR(30) NULL;
GO
