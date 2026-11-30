-- Firma: FRANCO LARA | Create date: 24/11/2026 | Separa banco, cuenta y CCI CTS de los datos de salarios.
USE [SistemaWebHYT];
GO
IF COL_LENGTH(N'dbo.TrabajadorHYT',N'BancoCts') IS NULL
BEGIN
    ALTER TABLE dbo.TrabajadorHYT ADD BancoCts NVARCHAR(80) NULL, CciCts VARCHAR(20) NULL;
    EXEC sys.sp_executesql N'UPDATE dbo.TrabajadorHYT SET BancoCts=N''BCP'' WHERE CuentaCts IS NOT NULL;';
END;
IF COL_LENGTH(N'dbo.TrabajadorHYT',N'CuentaCts') = 14
    ALTER TABLE dbo.TrabajadorHYT ALTER COLUMN CuentaCts VARCHAR(34) NULL;
GO
IF COL_LENGTH(N'dbo.PlanPagoDetalleHYT',N'CuentaCts') = 14
    ALTER TABLE dbo.PlanPagoDetalleHYT ALTER COLUMN CuentaCts VARCHAR(34) NULL;
GO
