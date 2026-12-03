-- Firma: FRANCO LARA | Create date: 02/12/2026 | Agrega los datos de anulación de los abonos a proveedores.
USE [SistemaWebHYT];
GO
IF COL_LENGTH(N'dbo.PagoProveedorHYT', N'FechaAnulacion') IS NULL
    ALTER TABLE dbo.PagoProveedorHYT ADD FechaAnulacion DATETIME2(3) NULL;
IF COL_LENGTH(N'dbo.PagoProveedorHYT', N'MotivoAnulacion') IS NULL
    ALTER TABLE dbo.PagoProveedorHYT ADD MotivoAnulacion NVARCHAR(300) NULL;
GO
IF OBJECT_ID(N'dbo.CK_PagoProveedorHYT_Anulacion', N'C') IS NULL
    ALTER TABLE dbo.PagoProveedorHYT WITH CHECK ADD CONSTRAINT CK_PagoProveedorHYT_Anulacion CHECK (
        (FechaAnulacion IS NULL AND MotivoAnulacion IS NULL)
        OR (FechaAnulacion IS NOT NULL AND MotivoAnulacion IS NOT NULL AND LEN(TRIM(MotivoAnulacion)) > 0));
GO
