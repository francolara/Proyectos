-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Catálogo SUNAT 54: bienes y servicios sujetos a detracción (SPOT).
-- =============================================
IF OBJECT_ID(N'dbo.CatSunatDetraccion', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CatSunatDetraccion
    (
        Codigo CHAR(3) NOT NULL CONSTRAINT PK_CatSunatDetraccion PRIMARY KEY,
        Descripcion NVARCHAR(250) NOT NULL,
        Porcentaje DECIMAL(5,2) NOT NULL,
        MontoMinimo DECIMAL(12,2) NOT NULL CONSTRAINT DF_CatSunatDetraccion_MontoMinimo DEFAULT (700.00),
        VigenciaDesde DATE NULL,
        Activo BIT NOT NULL CONSTRAINT DF_CatSunatDetraccion_Activo DEFAULT (1),
        CONSTRAINT CK_CatSunatDetraccion_Porcentaje CHECK (Porcentaje > 0 AND Porcentaje <= 100)
    );
END;
