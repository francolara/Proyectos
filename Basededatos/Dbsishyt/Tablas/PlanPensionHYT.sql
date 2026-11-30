-- Firma: FRANCO LARA | Create date: 24/11/2026 | Registra un correlativo permanente por mes de pensiones.
USE [SistemaWebHYT];
GO
IF OBJECT_ID(N'dbo.PlanPensionHYT',N'U') IS NULL
BEGIN
    CREATE TABLE dbo.PlanPensionHYT
    (
        PlanId BIGINT IDENTITY NOT NULL CONSTRAINT PK_PlanPensionHYT PRIMARY KEY,
        Mes DATE NOT NULL CONSTRAINT UQ_PlanPensionHYT_Mes UNIQUE,
        CONSTRAINT CK_PlanPensionHYT_Mes CHECK (DAY(Mes)=1)
    );
END;
GO
INSERT INTO dbo.PlanPensionHYT (Mes)
SELECT obligacion.Mes
FROM dbo.ObligacionPersonalHYT AS obligacion
WHERE NOT EXISTS (SELECT 1 FROM dbo.PlanPensionHYT AS periodo WITH (UPDLOCK,HOLDLOCK) WHERE periodo.Mes=obligacion.Mes)
GROUP BY obligacion.Mes;
GO
