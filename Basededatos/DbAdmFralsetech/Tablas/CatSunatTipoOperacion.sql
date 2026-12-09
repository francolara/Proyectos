-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Catálogo SUNAT 51: tipos de operación.
-- =============================================
IF OBJECT_ID(N'dbo.CatSunatTipoOperacion', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CatSunatTipoOperacion
    (
        Codigo CHAR(4) NOT NULL CONSTRAINT PK_CatSunatTipoOperacion PRIMARY KEY,
        Descripcion NVARCHAR(200) NOT NULL,
        Activo BIT NOT NULL CONSTRAINT DF_CatSunatTipoOperacion_Activo DEFAULT (1)
    );
END;
