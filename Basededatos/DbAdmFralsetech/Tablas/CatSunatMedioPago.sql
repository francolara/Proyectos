-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Catálogo SUNAT 59: medios de pago.
-- =============================================
IF OBJECT_ID(N'dbo.CatSunatMedioPago', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CatSunatMedioPago
    (
        Codigo CHAR(3) NOT NULL CONSTRAINT PK_CatSunatMedioPago PRIMARY KEY,
        Descripcion NVARCHAR(200) NOT NULL
    );
END;
