-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Modificado:    FRANCO LARA - 10/12/2026 | Correlativo de cotizaciones sin reinicio anual por defecto.
-- Description:   Tasa de IGV vigente y correlativo de cotizaciones. Idempotente.
-- =============================================
SET NOCOUNT ON;
SET XACT_ABORT ON;
BEGIN TRANSACTION;
IF NOT EXISTS (SELECT 1 FROM dbo.TasaIGV AS tasa)
    INSERT INTO dbo.TasaIGV (FechaDesde, FechaHasta, Valor) VALUES ('2011-03-01', NULL, 0.180000);
IF NOT EXISTS (SELECT 1 FROM dbo.CotizacionCorrelativo AS correlativo WHERE correlativo.Id = 1)
    INSERT INTO dbo.CotizacionCorrelativo (Id, Prefijo, IncluyeAnio, ReiniciaAnual, Digitos, Anio, Ultimo)
    VALUES (1, N'COT', 1, 0, 4, YEAR(SYSDATETIME()), 0);
COMMIT TRANSACTION;
