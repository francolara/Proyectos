-- Firma: FRANCO LARA | Create date: 24/11/2026 | Separa correlativos visibles de Planilla, CTS y Gratificaciones.
USE [SistemaWebHYT];
GO
IF COL_LENGTH(N'dbo.PlanPagoHYT', N'SeriePlan') IS NULL
    ALTER TABLE dbo.PlanPagoHYT ADD SeriePlan VARCHAR(10) NULL;
IF COL_LENGTH(N'dbo.PlanPagoHYT', N'NumeroPlan') IS NULL
    ALTER TABLE dbo.PlanPagoHYT ADD NumeroPlan BIGINT NULL;
GO
UPDATE dbo.PlanPagoHYT SET SeriePlan=CASE WHEN Frecuencia IN ('CTS','GRATIF') THEN Frecuencia ELSE 'PLANILLA' END
WHERE SeriePlan IS NULL;
;WITH Historico AS (
    SELECT periodo.PlanId, ROW_NUMBER() OVER (PARTITION BY periodo.SeriePlan ORDER BY periodo.PlanId) AS Numero
    FROM dbo.PlanPagoHYT AS periodo
)
UPDATE periodo SET NumeroPlan=historico.Numero
FROM dbo.PlanPagoHYT AS periodo
INNER JOIN Historico AS historico ON historico.PlanId=periodo.PlanId
WHERE periodo.NumeroPlan IS NULL;
GO
IF COLUMNPROPERTY(OBJECT_ID(N'dbo.PlanPagoHYT'),N'SeriePlan','AllowsNull')=1
    ALTER TABLE dbo.PlanPagoHYT ALTER COLUMN SeriePlan VARCHAR(10) NOT NULL;
IF COLUMNPROPERTY(OBJECT_ID(N'dbo.PlanPagoHYT'),N'NumeroPlan','AllowsNull')=1
    ALTER TABLE dbo.PlanPagoHYT ALTER COLUMN NumeroPlan BIGINT NOT NULL;
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id=OBJECT_ID(N'dbo.PlanPagoHYT') AND name=N'UX_PlanPagoHYT_SerieNumero')
    CREATE UNIQUE INDEX UX_PlanPagoHYT_SerieNumero ON dbo.PlanPagoHYT (SeriePlan,NumeroPlan);
GO
