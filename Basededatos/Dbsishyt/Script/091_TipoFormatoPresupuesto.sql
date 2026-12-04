-- Firma: FRANCO LARA | Create date: 03/12/2026 | Registra el tipo de formato por revisión de presupuesto.
USE [SistemaWebHYT];
GO
IF COL_LENGTH(N'dbo.PresupuestoRevision', N'TipoFormato') IS NULL
    ALTER TABLE dbo.PresupuestoRevision ADD TipoFormato NVARCHAR(8) NULL
        CONSTRAINT CK_PresupuestoRevision_TipoFormato CHECK (TipoFormato IN (N'NUEVO', N'ANTERIOR'));
GO
