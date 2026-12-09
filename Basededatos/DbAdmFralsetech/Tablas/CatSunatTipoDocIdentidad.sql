-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Catálogo SUNAT 06: tipos de documento de identidad.
-- =============================================
IF OBJECT_ID(N'dbo.CatSunatTipoDocIdentidad', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CatSunatTipoDocIdentidad
    (
        Codigo NVARCHAR(1) NOT NULL CONSTRAINT PK_CatSunatTipoDocIdentidad PRIMARY KEY,
        Descripcion NVARCHAR(150) NOT NULL,
        Abreviatura NVARCHAR(20) NOT NULL,
        Orden TINYINT NOT NULL,
        Activo BIT NOT NULL CONSTRAINT DF_CatSunatTipoDocIdentidad_Activo DEFAULT (1)
    );
END;
