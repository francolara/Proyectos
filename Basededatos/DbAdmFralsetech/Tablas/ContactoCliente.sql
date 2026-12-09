-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Contactos de cada cliente.
-- =============================================
IF OBJECT_ID(N'dbo.ContactoCliente', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.ContactoCliente
    (
        ContactoId BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_ContactoCliente PRIMARY KEY,
        ClienteId BIGINT NOT NULL CONSTRAINT FK_ContactoCliente_Cliente REFERENCES dbo.Cliente(ClienteId),
        Nombre NVARCHAR(150) NOT NULL,
        Cargo NVARCHAR(100) NULL,
        Correo NVARCHAR(256) NULL,
        Telefono NVARCHAR(50) NULL,
        Principal BIT NOT NULL CONSTRAINT DF_ContactoCliente_Principal DEFAULT (0),
        RecibeCotizaciones BIT NOT NULL CONSTRAINT DF_ContactoCliente_RecibeCotizaciones DEFAULT (1),
        RecibeComprobantes BIT NOT NULL CONSTRAINT DF_ContactoCliente_RecibeComprobantes DEFAULT (0),
        Activo BIT NOT NULL CONSTRAINT DF_ContactoCliente_Activo DEFAULT (1),
        FechaRegistro DATETIME2(3) NOT NULL CONSTRAINT DF_ContactoCliente_FechaRegistro DEFAULT (SYSUTCDATETIME()),
        UsuarioRegistro NVARCHAR(128) NOT NULL CONSTRAINT FK_ContactoCliente_UsuarioRegistro REFERENCES dbo.AspNetUsers(Id),
        FechaActualizacion DATETIME2(3) NULL,
        UsuarioActualizacion NVARCHAR(128) NULL CONSTRAINT FK_ContactoCliente_UsuarioActualizacion REFERENCES dbo.AspNetUsers(Id),
        VersionFila ROWVERSION NOT NULL
    );
    CREATE INDEX IX_ContactoCliente_Cliente ON dbo.ContactoCliente(ClienteId, Activo);
    CREATE UNIQUE INDEX UX_ContactoCliente_Principal ON dbo.ContactoCliente(ClienteId) WHERE Principal = 1 AND Activo = 1;
END;
