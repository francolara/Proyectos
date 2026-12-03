-- Firma: FRANCO LARA | Create date: 02/12/2026 | Crea correlativos independientes para los maestros.
USE [SistemaWebHYT];
GO
IF OBJECT_ID(N'dbo.SecuenciaCodigoCliente',N'SO') IS NULL
    CREATE SEQUENCE dbo.SecuenciaCodigoCliente AS BIGINT START WITH 1 INCREMENT BY 1 NO CYCLE NO CACHE;
IF OBJECT_ID(N'dbo.SecuenciaCodigoTienda',N'SO') IS NULL
    CREATE SEQUENCE dbo.SecuenciaCodigoTienda AS BIGINT START WITH 1 INCREMENT BY 1 NO CYCLE NO CACHE;
IF OBJECT_ID(N'dbo.SecuenciaCodigoZona',N'SO') IS NULL
    CREATE SEQUENCE dbo.SecuenciaCodigoZona AS BIGINT START WITH 1 INCREMENT BY 1 NO CYCLE NO CACHE;
IF OBJECT_ID(N'dbo.SecuenciaCodigoEspecialidad',N'SO') IS NULL
    CREATE SEQUENCE dbo.SecuenciaCodigoEspecialidad AS BIGINT START WITH 1 INCREMENT BY 1 NO CYCLE NO CACHE;
IF OBJECT_ID(N'dbo.SecuenciaCodigoTipoServicio',N'SO') IS NULL
    CREATE SEQUENCE dbo.SecuenciaCodigoTipoServicio AS BIGINT START WITH 1 INCREMENT BY 1 NO CYCLE NO CACHE;
IF OBJECT_ID(N'dbo.SecuenciaCodigoTarifario',N'SO') IS NULL
    CREATE SEQUENCE dbo.SecuenciaCodigoTarifario AS BIGINT START WITH 1 INCREMENT BY 1 NO CYCLE NO CACHE;
IF OBJECT_ID(N'dbo.SecuenciaCodigoTarifaMaterial',N'SO') IS NULL
    CREATE SEQUENCE dbo.SecuenciaCodigoTarifaMaterial AS BIGINT START WITH 1 INCREMENT BY 1 NO CYCLE NO CACHE;
GO
