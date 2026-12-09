-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Cotizaciones comerciales. Cada fila es una versión (v1, v2...) del mismo número; solo la vigente se edita.
-- =============================================
IF OBJECT_ID(N'dbo.Cotizacion', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.Cotizacion
    (
        CotizacionId BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_Cotizacion PRIMARY KEY,
        Numero NVARCHAR(30) NOT NULL,
        Version SMALLINT NOT NULL CONSTRAINT DF_Cotizacion_Version DEFAULT (1),
        Vigente BIT NOT NULL CONSTRAINT DF_Cotizacion_Vigente DEFAULT (1),
        Estado NVARCHAR(12) NOT NULL CONSTRAINT DF_Cotizacion_Estado DEFAULT (N'BORRADOR'),
        ClienteId BIGINT NOT NULL CONSTRAINT FK_Cotizacion_Cliente REFERENCES dbo.Cliente(ClienteId),
        ContactoId BIGINT NULL CONSTRAINT FK_Cotizacion_Contacto REFERENCES dbo.ContactoCliente(ContactoId),
        FechaEmision DATE NOT NULL,
        ValidezDias SMALLINT NOT NULL,
        Moneda NVARCHAR(3) NOT NULL CONSTRAINT FK_Cotizacion_Moneda REFERENCES dbo.Moneda(Codigo),
        PreciosIncluyenIGV BIT NOT NULL CONSTRAINT DF_Cotizacion_PreciosIncluyenIGV DEFAULT (0),
        TasaIGV DECIMAL(5,4) NOT NULL,
        Asunto NVARCHAR(250) NOT NULL,
        Resumen NVARCHAR(4000) NULL,
        CondicionesPago NVARCHAR(1000) NULL,
        PlazoEntrega NVARCHAR(500) NULL,
        Consideraciones NVARCHAR(MAX) NULL,
        NombreFirmante NVARCHAR(150) NULL,
        CargoFirmante NVARCHAR(150) NULL,
        Subtotal DECIMAL(14,2) NOT NULL CONSTRAINT DF_Cotizacion_Subtotal DEFAULT (0),
        Igv DECIMAL(14,2) NOT NULL CONSTRAINT DF_Cotizacion_Igv DEFAULT (0),
        Total DECIMAL(14,2) NOT NULL CONSTRAINT DF_Cotizacion_Total DEFAULT (0),
        CodigoDetraccion CHAR(3) NULL CONSTRAINT FK_Cotizacion_Detraccion REFERENCES dbo.CatSunatDetraccion(Codigo),
        MotivoEstado NVARCHAR(500) NULL,
        FechaRegistro DATETIME2(3) NOT NULL CONSTRAINT DF_Cotizacion_FechaRegistro DEFAULT (SYSUTCDATETIME()),
        UsuarioRegistro NVARCHAR(128) NOT NULL CONSTRAINT FK_Cotizacion_UsuarioRegistro REFERENCES dbo.AspNetUsers(Id),
        FechaActualizacion DATETIME2(3) NULL,
        UsuarioActualizacion NVARCHAR(128) NULL CONSTRAINT FK_Cotizacion_UsuarioActualizacion REFERENCES dbo.AspNetUsers(Id),
        VersionFila ROWVERSION NOT NULL,
        CONSTRAINT CK_Cotizacion_Estado CHECK (Estado IN (N'BORRADOR', N'ENVIADA', N'ACEPTADA', N'RECHAZADA', N'VENCIDA', N'FACTURADA', N'REEMPLAZADA')),
        CONSTRAINT CK_Cotizacion_Validez CHECK (ValidezDias BETWEEN 1 AND 365),
        CONSTRAINT CK_Cotizacion_Version CHECK (Version BETWEEN 1 AND 999)
    );
    CREATE UNIQUE INDEX UX_Cotizacion_NumeroVersion ON dbo.Cotizacion(Numero, Version);
    CREATE UNIQUE INDEX UX_Cotizacion_Vigente ON dbo.Cotizacion(Numero) WHERE Vigente = 1;
    CREATE INDEX IX_Cotizacion_Cliente ON dbo.Cotizacion(ClienteId);
END;
