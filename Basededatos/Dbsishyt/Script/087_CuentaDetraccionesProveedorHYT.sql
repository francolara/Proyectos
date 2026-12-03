-- Firma: FRANCO LARA | Create date: 02/12/2026 | Agrega la cuenta opcional de detracciones del proveedor.
USE [SistemaWebHYT];
GO
IF COL_LENGTH(N'dbo.ProveedorHYT', N'CuentaDetracciones') IS NULL
    ALTER TABLE dbo.ProveedorHYT ADD CuentaDetracciones VARCHAR(11) NULL
        CONSTRAINT CK_ProveedorHYT_CuentaDetracciones CHECK (
            DATALENGTH(CuentaDetracciones) = 11
            AND CuentaDetracciones COLLATE Latin1_General_100_BIN2 NOT LIKE '%[^0-9]%');
GO
