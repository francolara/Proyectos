-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Resúmenes diarios de boletas (RC) y comunicaciones de baja de facturas (RA) enviados con sendSummary.
-- =============================================
IF OBJECT_ID(N'dbo.ResumenSunat', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.ResumenSunat
    (
        ResumenSunatId BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_ResumenSunat PRIMARY KEY,
        Tipo CHAR(2) NOT NULL,
        Identificador NVARCHAR(30) NOT NULL,
        FechaReferencia DATE NOT NULL,
        FechaGeneracion DATE NOT NULL,
        Estado NVARCHAR(12) NOT NULL CONSTRAINT DF_ResumenSunat_Estado DEFAULT (N'GENERADO'),
        Ticket NVARCHAR(60) NULL,
        XmlFirmado NVARCHAR(MAX) NULL,
        CdrZip VARBINARY(MAX) NULL,
        CodigoRespuesta NVARCHAR(10) NULL,
        MensajeRespuesta NVARCHAR(2000) NULL,
        FechaRegistro DATETIME2(3) NOT NULL CONSTRAINT DF_ResumenSunat_FechaRegistro DEFAULT (SYSUTCDATETIME()),
        UsuarioRegistro NVARCHAR(128) NOT NULL CONSTRAINT FK_ResumenSunat_Usuario REFERENCES dbo.AspNetUsers(Id),
        FechaActualizacion DATETIME2(3) NULL,
        CONSTRAINT CK_ResumenSunat_Tipo CHECK (Tipo IN ('RC', 'RA')),
        CONSTRAINT CK_ResumenSunat_Estado CHECK (Estado IN (N'GENERADO', N'ENVIADO', N'ACEPTADO', N'RECHAZADO'))
    );
    CREATE UNIQUE INDEX UX_ResumenSunat_Identificador ON dbo.ResumenSunat(Identificador);
END;
