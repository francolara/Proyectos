-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Catálogo SUNAT 52: códigos de leyendas.
-- =============================================
IF OBJECT_ID(N'dbo.CatSunatLeyenda', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CatSunatLeyenda
    (
        Codigo CHAR(4) NOT NULL CONSTRAINT PK_CatSunatLeyenda PRIMARY KEY,
        Descripcion NVARCHAR(250) NOT NULL
    );
END;
