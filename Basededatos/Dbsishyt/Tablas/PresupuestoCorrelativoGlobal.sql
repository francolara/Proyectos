-- Firma: FRANCO LARA | Create date: 30/11/2026 | Define el contador global de presupuestos.
USE [SistemaWebHYT];
GO
SET NOCOUNT ON;
IF OBJECT_ID(N'dbo.PresupuestoCorrelativoGlobal', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.PresupuestoCorrelativoGlobal
    (
        Id TINYINT NOT NULL CONSTRAINT PK_PresupuestoCorrelativoGlobal PRIMARY KEY
            CONSTRAINT CK_PresupuestoCorrelativoGlobal_Id CHECK (Id = 1),
        Ultimo BIGINT NOT NULL CONSTRAINT CK_PresupuestoCorrelativoGlobal_Ultimo CHECK (Ultimo >= 0)
    );
END;
GO
