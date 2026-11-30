-- Firma: FRANCO LARA | Create date: 24/11/2026 | Agrega evidencia de pago y habilita periodos semestrales y la cuenta histórica de destino CTS.
USE [SistemaWebHYT];
GO
IF COL_LENGTH(N'dbo.PlanPagoHYT', N'ObservacionPago') IS NULL
    ALTER TABLE dbo.PlanPagoHYT ADD ObservacionPago NVARCHAR(1000) NULL, AdjuntosPago NVARCHAR(MAX) NULL;
GO
IF EXISTS (SELECT 1 FROM sys.check_constraints
    WHERE parent_object_id = OBJECT_ID(N'dbo.PlanPagoHYT') AND name = N'CK_PlanPagoHYT_Rango'
        AND CHARINDEX('GRATIF', definition) = 0)
BEGIN
    ALTER TABLE dbo.PlanPagoHYT DROP CONSTRAINT CK_PlanPagoHYT_Rango;
    ALTER TABLE dbo.PlanPagoHYT ADD CONSTRAINT CK_PlanPagoHYT_Rango CHECK
        (Desde <= Hasta AND Frecuencia IN ('SEMANAL', 'QUINCENAL', 'MENSUAL', 'CTS', 'GRATIF'));
END;
GO
IF COL_LENGTH(N'dbo.PlanPagoDetalleHYT', N'CuentaCts') IS NULL
    ALTER TABLE dbo.PlanPagoDetalleHYT ADD CuentaCts VARCHAR(34) NULL;
GO
