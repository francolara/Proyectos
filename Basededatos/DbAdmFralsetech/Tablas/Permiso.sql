-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Catálogo de permisos del sistema.
-- =============================================
IF OBJECT_ID(N'dbo.Permiso', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.Permiso
    (
        Codigo NVARCHAR(80) NOT NULL CONSTRAINT PK_Permiso PRIMARY KEY,
        Descripcion NVARCHAR(200) NOT NULL
    );
END;
