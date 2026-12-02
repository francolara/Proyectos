-- Firma: FRANCO LARA | Create date: 02/12/2026 | Excluye las series PS y PPTO del contador historico.
-- Firma: FRANCO LARA | Create date: 30/11/2026 | Inicializa el correlativo global a partir del mayor valor histórico.
USE [SistemaWebHYT];
GO
SET NOCOUNT ON;
SET XACT_ABORT ON;
BEGIN TRANSACTION;
IF NOT EXISTS (SELECT 1 FROM dbo.PresupuestoCorrelativoGlobal WITH (UPDLOCK, HOLDLOCK) WHERE Id = 1)
BEGIN
    INSERT INTO dbo.PresupuestoCorrelativoGlobal (Id, Ultimo)
    SELECT 1, COALESCE(MAX(historial.Ultimo), 0)
    FROM
    (
        SELECT mensual.Ultimo FROM dbo.PresupuestoCorrelativoMensual AS mensual
        UNION ALL
        SELECT TRY_CONVERT(BIGINT, SUBSTRING(p.NumeroPresupuesto, 7, 34))
        FROM dbo.Presupuesto AS p
        WHERE p.NumeroPresupuesto NOT LIKE N'%[^0-9]%'
    ) AS historial;
END;
COMMIT TRANSACTION;
GO
