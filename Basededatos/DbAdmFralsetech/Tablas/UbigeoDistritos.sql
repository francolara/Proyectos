-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Distritos (INEI), código de ubigeo de seis dígitos.
-- =============================================
IF OBJECT_ID(N'dbo.UbigeoDistritos', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.UbigeoDistritos
    (
        CodigoUbigeo CHAR(6) NOT NULL CONSTRAINT PK_UbigeoDistritos PRIMARY KEY,
        CodigoDepartamento CHAR(2) NOT NULL CONSTRAINT FK_UbigeoDistritos_Departamento REFERENCES dbo.UbigeoDepartamentos(CodigoDepartamento),
        CodigoProvincia CHAR(4) NOT NULL CONSTRAINT FK_UbigeoDistritos_Provincia REFERENCES dbo.UbigeoProvincias(CodigoProvincia),
        Nombre NVARCHAR(150) NOT NULL,
        Activo BIT NOT NULL CONSTRAINT DF_UbigeoDistritos_Activo DEFAULT (1)
    );
END;
