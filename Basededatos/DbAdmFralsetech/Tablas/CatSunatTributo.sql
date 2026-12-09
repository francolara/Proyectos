-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Catálogo SUNAT 05: códigos de tributos.
-- =============================================
IF OBJECT_ID(N'dbo.CatSunatTributo', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CatSunatTributo
    (
        Codigo CHAR(4) NOT NULL CONSTRAINT PK_CatSunatTributo PRIMARY KEY,
        Nombre NVARCHAR(10) NOT NULL,
        CodigoInternacional CHAR(3) NOT NULL,
        Descripcion NVARCHAR(150) NOT NULL
    );
END;
