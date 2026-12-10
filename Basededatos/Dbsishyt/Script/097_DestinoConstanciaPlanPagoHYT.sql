-- Firma: FRANCO LARA | Create date: 10/12/2026 | Conserva el banco y los últimos cuatro dígitos de la cuenta al cerrar nuevos pagos.
USE [SistemaWebHYT];
GO
SET NOCOUNT ON;

IF COL_LENGTH(N'dbo.PlanPagoDetalleHYT', N'AbonoCapturado') IS NULL
    ALTER TABLE dbo.PlanPagoDetalleHYT ADD AbonoCapturado BIT NOT NULL
        CONSTRAINT DF_PlanPagoDetalleHYT_AbonoCapturado DEFAULT (0);
IF COL_LENGTH(N'dbo.PlanPagoDetalleHYT', N'BancoAbono') IS NULL
    ALTER TABLE dbo.PlanPagoDetalleHYT ADD BancoAbono NVARCHAR(80) NULL;
IF COL_LENGTH(N'dbo.PlanPagoDetalleHYT', N'CuentaAbonoUltimos4') IS NULL
    ALTER TABLE dbo.PlanPagoDetalleHYT ADD CuentaAbonoUltimos4 VARCHAR(4) NULL;
GO
