-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Catálogo SUNAT 01: tipos de comprobante.
-- =============================================
IF OBJECT_ID(N'dbo.CatSunatTipoComprobante', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CatSunatTipoComprobante
    (
        Codigo CHAR(2) NOT NULL CONSTRAINT PK_CatSunatTipoComprobante PRIMARY KEY,
        Descripcion NVARCHAR(150) NOT NULL,
        Activo BIT NOT NULL CONSTRAINT DF_CatSunatTipoComprobante_Activo DEFAULT (1)
    );
END;
