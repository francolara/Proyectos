-- Firma: FRANCO LARA | Create date: 02/12/2026 | Registra la hora local de envío por revisión cuando se conoce.
USE [SistemaWebHYT];
GO
IF COL_LENGTH(N'dbo.PresupuestoRevision', N'HoraEnvio') IS NULL
    ALTER TABLE dbo.PresupuestoRevision ADD HoraEnvio TIME(0) NULL;
GO
