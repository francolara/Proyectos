-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Catálogo SUNAT 03: unidades de medida (UN/ECE Rec 20).
-- =============================================
IF OBJECT_ID(N'dbo.CatSunatUnidadMedida', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CatSunatUnidadMedida
    (
        Codigo NVARCHAR(3) NOT NULL CONSTRAINT PK_CatSunatUnidadMedida PRIMARY KEY,
        Descripcion NVARCHAR(150) NOT NULL,
        Activo BIT NOT NULL CONSTRAINT DF_CatSunatUnidadMedida_Activo DEFAULT (1)
    );
END;
