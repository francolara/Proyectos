-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Clientes (personas jurídicas y naturales).
-- =============================================
IF OBJECT_ID(N'dbo.SecuenciaCodigoCliente', N'SO') IS NULL
    CREATE SEQUENCE dbo.SecuenciaCodigoCliente AS BIGINT START WITH 1 INCREMENT BY 1;
IF OBJECT_ID(N'dbo.Cliente', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.Cliente
    (
        ClienteId BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_Cliente PRIMARY KEY,
        Codigo NVARCHAR(40) NOT NULL,
        TipoEntidad NVARCHAR(20) NOT NULL,
        TipoIdentificacion NVARCHAR(1) NOT NULL CONSTRAINT FK_Cliente_TipoDocIdentidad REFERENCES dbo.CatSunatTipoDocIdentidad(Codigo),
        NumeroIdentificacion NVARCHAR(15) NULL,
        RazonSocial NVARCHAR(200) NULL,
        Nombres NVARCHAR(150) NULL,
        Apellidos NVARCHAR(150) NULL,
        NombreComercial NVARCHAR(200) NULL,
        DireccionFiscal NVARCHAR(300) NULL,
        CodigoUbigeo CHAR(6) NULL CONSTRAINT FK_Cliente_Ubigeo REFERENCES dbo.UbigeoDistritos(CodigoUbigeo),
        CorreoComprobantes NVARCHAR(256) NULL,
        Telefono NVARCHAR(50) NULL,
        CondicionPago NVARCHAR(10) NOT NULL CONSTRAINT DF_Cliente_CondicionPago DEFAULT (N'CONTADO'),
        DiasCredito SMALLINT NULL,
        AgenteRetencion BIT NOT NULL CONSTRAINT DF_Cliente_AgenteRetencion DEFAULT (0),
        Activo BIT NOT NULL CONSTRAINT DF_Cliente_Activo DEFAULT (1),
        FechaRegistro DATETIME2(3) NOT NULL CONSTRAINT DF_Cliente_FechaRegistro DEFAULT (SYSUTCDATETIME()),
        UsuarioRegistro NVARCHAR(128) NOT NULL CONSTRAINT FK_Cliente_UsuarioRegistro REFERENCES dbo.AspNetUsers(Id),
        FechaActualizacion DATETIME2(3) NULL,
        UsuarioActualizacion NVARCHAR(128) NULL CONSTRAINT FK_Cliente_UsuarioActualizacion REFERENCES dbo.AspNetUsers(Id),
        VersionFila ROWVERSION NOT NULL,
        CONSTRAINT CK_Cliente_TipoEntidad CHECK (TipoEntidad IN (N'JURIDICA', N'NATURAL')),
        CONSTRAINT CK_Cliente_CondicionPago CHECK (CondicionPago IN (N'CONTADO', N'CREDITO')),
        CONSTRAINT CK_Cliente_DiasCredito CHECK ((CondicionPago = N'CONTADO' AND DiasCredito IS NULL) OR (CondicionPago = N'CREDITO' AND DiasCredito BETWEEN 1 AND 365))
    );
    CREATE UNIQUE INDEX UX_Cliente_Codigo ON dbo.Cliente(Codigo);
    CREATE UNIQUE INDEX UX_Cliente_Documento ON dbo.Cliente(TipoIdentificacion, NumeroIdentificacion) WHERE NumeroIdentificacion IS NOT NULL;
END;
