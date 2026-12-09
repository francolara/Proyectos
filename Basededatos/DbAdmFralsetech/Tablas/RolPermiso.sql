-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Permisos asignados a cada perfil.
-- =============================================
IF OBJECT_ID(N'dbo.RolPermiso', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.RolPermiso
    (
        RoleId NVARCHAR(128) NOT NULL CONSTRAINT FK_RolPermiso_Rol REFERENCES dbo.AspNetRoles(Id),
        CodigoPermiso NVARCHAR(80) NOT NULL CONSTRAINT FK_RolPermiso_Permiso REFERENCES dbo.Permiso(Codigo),
        CONSTRAINT PK_RolPermiso PRIMARY KEY (RoleId, CodigoPermiso)
    );
END;
