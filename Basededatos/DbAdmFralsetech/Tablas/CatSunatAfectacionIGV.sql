-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Catálogo SUNAT 07: tipos de afectación del IGV.
-- =============================================
IF OBJECT_ID(N'dbo.CatSunatAfectacionIGV', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CatSunatAfectacionIGV
    (
        Codigo CHAR(2) NOT NULL CONSTRAINT PK_CatSunatAfectacionIGV PRIMARY KEY,
        Descripcion NVARCHAR(150) NOT NULL,
        CodigoTributo CHAR(4) NOT NULL CONSTRAINT FK_CatSunatAfectacionIGV_Tributo REFERENCES dbo.CatSunatTributo(Codigo),
        Onerosa BIT NOT NULL,
        Activo BIT NOT NULL CONSTRAINT DF_CatSunatAfectacionIGV_Activo DEFAULT (1)
    );
END;
