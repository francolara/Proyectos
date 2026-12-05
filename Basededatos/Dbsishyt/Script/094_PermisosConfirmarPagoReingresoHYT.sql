-- Firma: FRANCO LARA | Create date: 05/12/2026 | Habilita a la aplicación la confirmación de pagos y el reingreso de cesados.
USE [SistemaWebHYT];
GO
SET NOCOUNT ON;
GRANT EXECUTE ON OBJECT::dbo.spu_PlanPagoHYT_ConfirmarPago TO hyt_app_executor;
GRANT EXECUTE ON OBJECT::dbo.spu_CeseTrabajadorHYT_Reingresar TO hyt_app_executor;
GO
