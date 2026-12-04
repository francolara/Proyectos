-- Firma: FRANCO LARA | Create date: 04/12/2026 | Agrega la referencia libre y el tipo de comprobante de pago del proveedor.
USE [SistemaWebHYT];
GO
IF COL_LENGTH(N'dbo.ProveedorHYT', N'Referencia') IS NULL
    ALTER TABLE dbo.ProveedorHYT ADD Referencia NVARCHAR(150) NULL;
IF COL_LENGTH(N'dbo.ProveedorHYT', N'ComprobantePago') IS NULL
    ALTER TABLE dbo.ProveedorHYT ADD ComprobantePago VARCHAR(20) NULL;
GO
IF OBJECT_ID(N'dbo.CK_ProveedorHYT_Referencia', N'C') IS NULL
    ALTER TABLE dbo.ProveedorHYT WITH CHECK ADD CONSTRAINT CK_ProveedorHYT_Referencia
        CHECK (Referencia IS NULL OR LEN(TRIM(Referencia)) > 0);
IF OBJECT_ID(N'dbo.CK_ProveedorHYT_ComprobantePago', N'C') IS NULL
    ALTER TABLE dbo.ProveedorHYT WITH CHECK ADD CONSTRAINT CK_ProveedorHYT_ComprobantePago
        CHECK (ComprobantePago IS NULL OR ComprobantePago IN ('FACTURA', 'RECIBO_HONORARIOS', 'LIBRE'));
GO
