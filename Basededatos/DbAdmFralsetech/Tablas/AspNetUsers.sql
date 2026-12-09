-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Usuarios del sistema (correo como usuario de acceso).
-- =============================================
IF OBJECT_ID(N'dbo.AspNetUsers', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.AspNetUsers
    (
        Id NVARCHAR(128) NOT NULL CONSTRAINT PK_AspNetUsers PRIMARY KEY,
        UserName NVARCHAR(256) NULL,
        NormalizedUserName NVARCHAR(256) NULL,
        Email NVARCHAR(256) NULL,
        NormalizedEmail NVARCHAR(256) NULL,
        EmailConfirmed BIT NOT NULL CONSTRAINT DF_AspNetUsers_EmailConfirmed DEFAULT (0),
        PasswordHash NVARCHAR(MAX) NULL,
        SecurityStamp NVARCHAR(MAX) NULL,
        ConcurrencyStamp NVARCHAR(MAX) NULL,
        PhoneNumber NVARCHAR(MAX) NULL,
        PhoneNumberConfirmed BIT NOT NULL CONSTRAINT DF_AspNetUsers_PhoneNumberConfirmed DEFAULT (0),
        TwoFactorEnabled BIT NOT NULL CONSTRAINT DF_AspNetUsers_TwoFactorEnabled DEFAULT (0),
        LockoutEnd DATETIMEOFFSET NULL,
        LockoutEnabled BIT NOT NULL CONSTRAINT DF_AspNetUsers_LockoutEnabled DEFAULT (1),
        AccessFailedCount INT NOT NULL CONSTRAINT DF_AspNetUsers_AccessFailedCount DEFAULT (0),
        Nombres NVARCHAR(150) NOT NULL,
        Apellidos NVARCHAR(150) NOT NULL CONSTRAINT DF_AspNetUsers_Apellidos DEFAULT (N''),
        Activo BIT NOT NULL CONSTRAINT DF_AspNetUsers_Activo DEFAULT (1),
        DebeCambiarClave BIT NOT NULL CONSTRAINT DF_AspNetUsers_DebeCambiarClave DEFAULT (0),
        FechaCambioClave DATETIME2(3) NULL,
        UltimoIngreso DATETIME2(3) NULL,
        FechaRegistro DATETIME2(3) NOT NULL CONSTRAINT DF_AspNetUsers_FechaRegistro DEFAULT (SYSUTCDATETIME()),
        UsuarioRegistro NVARCHAR(128) NULL,
        FechaActualizacion DATETIME2(3) NULL,
        UsuarioActualizacion NVARCHAR(128) NULL
    );
    CREATE UNIQUE INDEX UX_AspNetUsers_NormalizedUserName ON dbo.AspNetUsers(NormalizedUserName) WHERE NormalizedUserName IS NOT NULL;
    CREATE UNIQUE INDEX UX_AspNetUsers_NormalizedEmail ON dbo.AspNetUsers(NormalizedEmail) WHERE NormalizedEmail IS NOT NULL;
END;
