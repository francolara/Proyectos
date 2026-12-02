-- Firma: FRANCO LARA | Create date: 02/12/2026 | Inicializa los contadores independientes de emergencia e invitacion.
USE [SistemaWebHYT];
GO
SET NOCOUNT ON;
SET XACT_ABORT ON;

IF OBJECT_ID(N'dbo.PresupuestoCorrelativoSerie', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.PresupuestoCorrelativoSerie
    (
        TipoAtencion NVARCHAR(20) NOT NULL CONSTRAINT PK_PresupuestoCorrelativoSerie PRIMARY KEY
            CONSTRAINT CK_PresupuestoCorrelativoSerie_Tipo CHECK (TipoAtencion IN (N'EMERGENCIA', N'INVITACION')),
        Ultimo BIGINT NOT NULL CONSTRAINT CK_PresupuestoCorrelativoSerie_Ultimo CHECK (Ultimo >= 0)
    );
END;

INSERT INTO dbo.PresupuestoCorrelativoSerie (TipoAtencion, Ultimo)
SELECT series.TipoAtencion, 0
FROM (VALUES (N'EMERGENCIA'), (N'INVITACION')) AS series(TipoAtencion)
WHERE NOT EXISTS
(
    SELECT 1 FROM dbo.PresupuestoCorrelativoSerie AS contador WITH (UPDLOCK, HOLDLOCK)
    WHERE contador.TipoAtencion = series.TipoAtencion
);
GO
