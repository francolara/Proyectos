-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Perfiles de acceso.
-- =============================================
IF OBJECT_ID(N'dbo.AspNetRoles', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.AspNetRoles
    (
        Id NVARCHAR(128) NOT NULL CONSTRAINT PK_AspNetRoles PRIMARY KEY,
        Name NVARCHAR(256) NULL,
        NormalizedName NVARCHAR(256) NULL,
        ConcurrencyStamp NVARCHAR(MAX) NULL,
        FechaRegistro DATETIME2(3) NOT NULL CONSTRAINT DF_AspNetRoles_FechaRegistro DEFAULT (SYSUTCDATETIME()),
        FechaActualizacion DATETIME2(3) NULL,
        UsuarioRegistro NVARCHAR(128) NULL,
        UsuarioActualizacion NVARCHAR(128) NULL
    );
    CREATE UNIQUE INDEX UX_AspNetRoles_NormalizedName ON dbo.AspNetRoles(NormalizedName) WHERE NormalizedName IS NOT NULL;
END;
