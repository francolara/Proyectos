-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Perfil asignado a cada usuario.
-- =============================================
IF OBJECT_ID(N'dbo.AspNetUserRoles', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.AspNetUserRoles
    (
        UserId NVARCHAR(128) NOT NULL CONSTRAINT FK_AspNetUserRoles_Usuario REFERENCES dbo.AspNetUsers(Id),
        RoleId NVARCHAR(128) NOT NULL CONSTRAINT FK_AspNetUserRoles_Rol REFERENCES dbo.AspNetRoles(Id),
        CONSTRAINT PK_AspNetUserRoles PRIMARY KEY (UserId, RoleId)
    );
    CREATE INDEX IX_AspNetUserRoles_RoleId ON dbo.AspNetUserRoles(RoleId);
END;
