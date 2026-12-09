-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Firmas disponibles para cotizaciones y documentos.
-- =============================================
IF OBJECT_ID(N'dbo.FirmaDocumento', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.FirmaDocumento
    (
        FirmaId BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_FirmaDocumento PRIMARY KEY,
        Nombre NVARCHAR(150) NOT NULL,
        ArchivoJson NVARCHAR(2000) NOT NULL,
        Predeterminada BIT NOT NULL CONSTRAINT DF_FirmaDocumento_Predeterminada DEFAULT (0),
        Activo BIT NOT NULL CONSTRAINT DF_FirmaDocumento_Activo DEFAULT (1),
        FechaRegistro DATETIME2(3) NOT NULL CONSTRAINT DF_FirmaDocumento_FechaRegistro DEFAULT (SYSUTCDATETIME()),
        UsuarioRegistro NVARCHAR(128) NOT NULL CONSTRAINT FK_FirmaDocumento_Usuario REFERENCES dbo.AspNetUsers(Id),
        CONSTRAINT CK_FirmaDocumento_Archivo CHECK (ISJSON(ArchivoJson) = 1)
    );
    CREATE UNIQUE INDEX UX_FirmaDocumento_Predeterminada ON dbo.FirmaDocumento(Predeterminada) WHERE Predeterminada = 1;
END;
