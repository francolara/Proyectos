-- Firma: FRANCO LARA | Create date: 24/11/2026 | Agrega evidencia de pago a las obligaciones previsionales.
USE [SistemaWebHYT];
GO
IF COL_LENGTH(N'dbo.ObligacionPersonalHYT', N'ObservacionPago') IS NULL
    ALTER TABLE dbo.ObligacionPersonalHYT ADD ObservacionPago NVARCHAR(1000) NULL, AdjuntosPago NVARCHAR(MAX) NULL;
GO
