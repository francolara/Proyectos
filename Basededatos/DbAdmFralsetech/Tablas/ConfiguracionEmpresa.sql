-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Datos del emisor, cotización y parámetros SUNAT (registro único Id = 1).
-- =============================================
IF OBJECT_ID(N'dbo.ConfiguracionEmpresa', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.ConfiguracionEmpresa
    (
        Id TINYINT NOT NULL CONSTRAINT PK_ConfiguracionEmpresa PRIMARY KEY CONSTRAINT CK_ConfiguracionEmpresa_Unico CHECK (Id = 1),
        Ruc NVARCHAR(11) NOT NULL,
        RazonSocial NVARCHAR(200) NOT NULL,
        NombreComercial NVARCHAR(200) NULL,
        Direccion NVARCHAR(300) NULL,
        CodigoUbigeo CHAR(6) NULL CONSTRAINT FK_ConfiguracionEmpresa_Ubigeo REFERENCES dbo.UbigeoDistritos(CodigoUbigeo),
        CodigoEstablecimiento CHAR(4) NOT NULL CONSTRAINT DF_ConfiguracionEmpresa_CodigoEstablecimiento DEFAULT ('0000'),
        Telefono NVARCHAR(50) NULL,
        Correo NVARCHAR(256) NULL,
        Web NVARCHAR(200) NULL,
        SubtituloCotizacion NVARCHAR(2000) NULL,
        ConsideracionesCotizacion NVARCHAR(MAX) NULL,
        ValidezCotizacionDias SMALLINT NOT NULL CONSTRAINT DF_ConfiguracionEmpresa_ValidezCotizacionDias DEFAULT (15),
        NombreFirmante NVARCHAR(150) NULL,
        CargoFirmante NVARCHAR(150) NULL,
        FirmaDocumentoJson NVARCHAR(2000) NULL,
        CuentaDetraccion NVARCHAR(30) NULL,
        CuentasBancarias NVARCHAR(1000) NULL,
        AmbienteSunat NVARCHAR(12) NOT NULL CONSTRAINT DF_ConfiguracionEmpresa_AmbienteSunat DEFAULT (N'BETA'),
        FechaRegistro DATETIME2(3) NOT NULL CONSTRAINT DF_ConfiguracionEmpresa_FechaRegistro DEFAULT (SYSUTCDATETIME()),
        UsuarioRegistro NVARCHAR(128) NOT NULL CONSTRAINT FK_ConfiguracionEmpresa_UsuarioRegistro REFERENCES dbo.AspNetUsers(Id),
        FechaActualizacion DATETIME2(3) NULL,
        UsuarioActualizacion NVARCHAR(128) NULL CONSTRAINT FK_ConfiguracionEmpresa_UsuarioActualizacion REFERENCES dbo.AspNetUsers(Id),
        VersionFila ROWVERSION NOT NULL,
        CONSTRAINT CK_ConfiguracionEmpresa_Ambiente CHECK (AmbienteSunat IN (N'BETA', N'PRODUCCION')),
        CONSTRAINT CK_ConfiguracionEmpresa_Validez CHECK (ValidezCotizacionDias BETWEEN 1 AND 365)
    );
END;
GO
-- 08/12/2026: cuentas bancarias de la empresa (texto libre) para la impresión de la cotización.
IF COL_LENGTH(N'dbo.ConfiguracionEmpresa', N'CuentasBancarias') IS NULL
    ALTER TABLE dbo.ConfiguracionEmpresa ADD CuentasBancarias NVARCHAR(1000) NULL;
