-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Catálogo SUNAT 16: tipo de precio de venta unitario.
-- =============================================
IF OBJECT_ID(N'dbo.CatSunatTipoPrecio', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CatSunatTipoPrecio
    (
        Codigo CHAR(2) NOT NULL CONSTRAINT PK_CatSunatTipoPrecio PRIMARY KEY,
        Descripcion NVARCHAR(150) NOT NULL
    );
END;
