-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Comprobantes electrónicos (factura 01, boleta 03, nota de crédito 07) con datos del cliente congelados,
--                totales, detracción, referencia de la NC y la respuesta de SUNAT.
-- =============================================
IF OBJECT_ID(N'dbo.Comprobante', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.Comprobante
    (
        ComprobanteId BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_Comprobante PRIMARY KEY,
        TipoComprobante CHAR(2) NOT NULL CONSTRAINT FK_Comprobante_Tipo REFERENCES dbo.CatSunatTipoComprobante(Codigo),
        Serie NVARCHAR(4) NOT NULL,
        Numero BIGINT NULL,
        Estado NVARCHAR(16) NOT NULL CONSTRAINT DF_Comprobante_Estado DEFAULT (N'BORRADOR'),
        FechaEmision DATE NOT NULL,
        FechaVencimiento DATE NULL,
        ClienteId BIGINT NOT NULL CONSTRAINT FK_Comprobante_Cliente REFERENCES dbo.Cliente(ClienteId),
        ContactoId BIGINT NULL CONSTRAINT FK_Comprobante_Contacto REFERENCES dbo.ContactoCliente(ContactoId),
        ClienteTipoDocumento NVARCHAR(1) NOT NULL,
        ClienteNumeroDocumento NVARCHAR(15) NOT NULL,
        ClienteNombre NVARCHAR(300) NOT NULL,
        ClienteDireccion NVARCHAR(500) NULL,
        ClienteCorreo NVARCHAR(256) NULL,
        Moneda NVARCHAR(3) NOT NULL CONSTRAINT FK_Comprobante_Moneda REFERENCES dbo.Moneda(Codigo),
        TipoCambio DECIMAL(10,4) NULL,
        FormaPago NVARCHAR(10) NOT NULL CONSTRAINT DF_Comprobante_FormaPago DEFAULT (N'CONTADO'),
        TipoOperacion CHAR(4) NOT NULL CONSTRAINT DF_Comprobante_TipoOperacion DEFAULT ('0101'),
        OrdenCompra NVARCHAR(30) NULL,
        CotizacionId BIGINT NULL CONSTRAINT FK_Comprobante_Cotizacion REFERENCES dbo.Cotizacion(CotizacionId),
        Observaciones NVARCHAR(1000) NULL,
        TasaIGV DECIMAL(5,4) NOT NULL,
        OperacionesGravadas DECIMAL(14,2) NOT NULL CONSTRAINT DF_Comprobante_Gravadas DEFAULT (0),
        OperacionesExoneradas DECIMAL(14,2) NOT NULL CONSTRAINT DF_Comprobante_Exoneradas DEFAULT (0),
        OperacionesInafectas DECIMAL(14,2) NOT NULL CONSTRAINT DF_Comprobante_Inafectas DEFAULT (0),
        Igv DECIMAL(14,2) NOT NULL CONSTRAINT DF_Comprobante_Igv DEFAULT (0),
        Total DECIMAL(14,2) NOT NULL CONSTRAINT DF_Comprobante_Total DEFAULT (0),
        MontoLetras NVARCHAR(300) NULL,
        CodigoDetraccion CHAR(3) NULL CONSTRAINT FK_Comprobante_Detraccion REFERENCES dbo.CatSunatDetraccion(Codigo),
        PorcentajeDetraccion DECIMAL(5,2) NULL,
        MontoDetraccion DECIMAL(14,2) NULL,
        CuentaDetraccion NVARCHAR(30) NULL,
        MontoNetoPendiente DECIMAL(14,2) NULL,
        ReferenciaComprobanteId BIGINT NULL CONSTRAINT FK_Comprobante_Referencia REFERENCES dbo.Comprobante(ComprobanteId),
        MotivoNotaCredito CHAR(2) NULL CONSTRAINT FK_Comprobante_MotivoNC REFERENCES dbo.CatSunatMotivoNotaCredito(Codigo),
        SustentoNotaCredito NVARCHAR(500) NULL,
        Avisos NVARCHAR(1000) NULL,
        NombreArchivo NVARCHAR(60) NULL,
        HashFirma NVARCHAR(100) NULL,
        XmlFirmado NVARCHAR(MAX) NULL,
        CdrZip VARBINARY(MAX) NULL,
        EstadoSunat NVARCHAR(12) NULL,
        CodigoRespuesta NVARCHAR(10) NULL,
        MensajeRespuesta NVARCHAR(2000) NULL,
        FechaEnvio DATETIME2(3) NULL,
        Intentos SMALLINT NOT NULL CONSTRAINT DF_Comprobante_Intentos DEFAULT (0),
        FechaRegistro DATETIME2(3) NOT NULL CONSTRAINT DF_Comprobante_FechaRegistro DEFAULT (SYSUTCDATETIME()),
        UsuarioRegistro NVARCHAR(128) NOT NULL CONSTRAINT FK_Comprobante_UsuarioRegistro REFERENCES dbo.AspNetUsers(Id),
        FechaActualizacion DATETIME2(3) NULL,
        UsuarioActualizacion NVARCHAR(128) NULL CONSTRAINT FK_Comprobante_UsuarioActualizacion REFERENCES dbo.AspNetUsers(Id),
        VersionFila ROWVERSION NOT NULL,
        CONSTRAINT CK_Comprobante_Estado CHECK (Estado IN (N'BORRADOR', N'EMITIDO', N'ACEPTADO', N'OBSERVADO', N'RECHAZADO', N'BAJA_PENDIENTE', N'ANULADO')),
        CONSTRAINT CK_Comprobante_Tipo CHECK (TipoComprobante IN ('01', '03', '07')),
        CONSTRAINT CK_Comprobante_FormaPago CHECK (FormaPago IN (N'CONTADO', N'CREDITO')),
        CONSTRAINT CK_Comprobante_Numero CHECK ((Estado = N'BORRADOR' AND Numero IS NULL) OR (Estado <> N'BORRADOR' AND Numero BETWEEN 1 AND 99999999)),
        CONSTRAINT CK_Comprobante_NC CHECK (TipoComprobante <> '07' OR (ReferenciaComprobanteId IS NOT NULL AND MotivoNotaCredito IS NOT NULL))
    );
    CREATE UNIQUE INDEX UX_Comprobante_SerieNumero ON dbo.Comprobante(TipoComprobante, Serie, Numero) WHERE Numero IS NOT NULL;
    CREATE INDEX IX_Comprobante_Cliente ON dbo.Comprobante(ClienteId);
    CREATE INDEX IX_Comprobante_Estado ON dbo.Comprobante(Estado, FechaEmision);
END;
GO
-- 05/12/2026: BAJA_PENDIENTE tiene 14 caracteres; se amplía Estado a NVARCHAR(16) en bases ya creadas.
IF COL_LENGTH(N'dbo.Comprobante', N'Estado') < 32
BEGIN
    DROP INDEX IX_Comprobante_Estado ON dbo.Comprobante;
    ALTER TABLE dbo.Comprobante DROP CONSTRAINT CK_Comprobante_Numero;
    ALTER TABLE dbo.Comprobante DROP CONSTRAINT CK_Comprobante_Estado;
    ALTER TABLE dbo.Comprobante DROP CONSTRAINT DF_Comprobante_Estado;
    ALTER TABLE dbo.Comprobante ALTER COLUMN Estado NVARCHAR(16) NOT NULL;
    ALTER TABLE dbo.Comprobante ADD CONSTRAINT DF_Comprobante_Estado DEFAULT (N'BORRADOR') FOR Estado;
    ALTER TABLE dbo.Comprobante ADD CONSTRAINT CK_Comprobante_Estado CHECK (Estado IN (N'BORRADOR', N'EMITIDO', N'ACEPTADO', N'OBSERVADO', N'RECHAZADO', N'BAJA_PENDIENTE', N'ANULADO'));
    ALTER TABLE dbo.Comprobante ADD CONSTRAINT CK_Comprobante_Numero CHECK ((Estado = N'BORRADOR' AND Numero IS NULL) OR (Estado <> N'BORRADOR' AND Numero BETWEEN 1 AND 99999999));
    CREATE INDEX IX_Comprobante_Estado ON dbo.Comprobante(Estado, FechaEmision);
END;
