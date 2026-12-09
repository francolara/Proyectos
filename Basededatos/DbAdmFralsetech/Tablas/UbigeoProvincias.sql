-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Provincias (INEI).
-- =============================================
IF OBJECT_ID(N'dbo.UbigeoProvincias', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.UbigeoProvincias
    (
        CodigoProvincia CHAR(4) NOT NULL CONSTRAINT PK_UbigeoProvincias PRIMARY KEY,
        CodigoDepartamento CHAR(2) NOT NULL CONSTRAINT FK_UbigeoProvincias_Departamento REFERENCES dbo.UbigeoDepartamentos(CodigoDepartamento),
        Nombre NVARCHAR(150) NOT NULL,
        Activo BIT NOT NULL CONSTRAINT DF_UbigeoProvincias_Activo DEFAULT (1)
    );
END;
