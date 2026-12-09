-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Catálogo SUNAT 09: tipos de nota de crédito.
-- =============================================
IF OBJECT_ID(N'dbo.CatSunatMotivoNotaCredito', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CatSunatMotivoNotaCredito
    (
        Codigo CHAR(2) NOT NULL CONSTRAINT PK_CatSunatMotivoNotaCredito PRIMARY KEY,
        Descripcion NVARCHAR(200) NOT NULL,
        Activo BIT NOT NULL CONSTRAINT DF_CatSunatMotivoNotaCredito_Activo DEFAULT (1)
    );
END;
