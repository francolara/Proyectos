-- Firma: FRANCO LARA | Create date: 24/11/2026 | Conserva los aportes de trabajadores por entidad.
USE [SistemaWebHYT];
GO
IF COL_LENGTH(N'dbo.ObligacionPersonalHYT',N'Aportes') IS NULL
    ALTER TABLE dbo.ObligacionPersonalHYT ADD Aportes NVARCHAR(MAX) NULL;
GO
