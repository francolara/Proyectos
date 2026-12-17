-- Firma: FRANCO LARA | Create date: 10/12/2026 | Autoriza al rol de la aplicación a ejecutar el marcado de subida de OC.
USE [SistemaWebHYT];
GO
GRANT EXECUTE ON OBJECT::dbo.spu_SeguimientoOC_MarcarSubida TO hyt_app_executor;
GO
