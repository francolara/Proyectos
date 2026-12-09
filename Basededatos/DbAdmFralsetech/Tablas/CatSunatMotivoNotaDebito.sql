-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Catálogo SUNAT 10: tipos de nota de débito.
-- =============================================
IF OBJECT_ID(N'dbo.CatSunatMotivoNotaDebito', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CatSunatMotivoNotaDebito
    (
        Codigo CHAR(2) NOT NULL CONSTRAINT PK_CatSunatMotivoNotaDebito PRIMARY KEY,
        Descripcion NVARCHAR(200) NOT NULL,
        Activo BIT NOT NULL CONSTRAINT DF_CatSunatMotivoNotaDebito_Activo DEFAULT (1)
    );
END;
