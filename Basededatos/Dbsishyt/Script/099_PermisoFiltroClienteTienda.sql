-- Firma: FRANCO LARA | Create date: 10/12/2026 | Habilita al usuario web para consultar el selector de cliente y tienda.
USE [SistemaWebHYT];
GO
GRANT EXECUTE ON OBJECT::dbo.spu_FiltroClienteTienda_Consultar TO hyt_app_executor;
GO
