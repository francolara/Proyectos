-- Firma: FRANCO LARA | Create date: 10/12/2026 | Agrega la fecha de subida a plataforma sin asignar fechas a las OC históricas.
USE [SistemaWebHYT];
GO
SET NOCOUNT ON;

IF COL_LENGTH(N'dbo.OrdenCompraCliente',N'FechaSubidaPlataforma') IS NULL
    ALTER TABLE dbo.OrdenCompraCliente ADD FechaSubidaPlataforma DATE NULL;
GO
