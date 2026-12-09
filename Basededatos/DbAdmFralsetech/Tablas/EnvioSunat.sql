-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Bitácora de envíos a SUNAT (sendBill, sendSummary, getStatus): resultado de cada intento, sin credenciales.
-- =============================================
IF OBJECT_ID(N'dbo.EnvioSunat', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.EnvioSunat
    (
        EnvioSunatId BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_EnvioSunat PRIMARY KEY,
        Operacion NVARCHAR(20) NOT NULL,
        Ambiente NVARCHAR(12) NOT NULL,
        ComprobanteId BIGINT NULL CONSTRAINT FK_EnvioSunat_Comprobante REFERENCES dbo.Comprobante(ComprobanteId),
        ResumenSunatId BIGINT NULL,
        NombreArchivo NVARCHAR(60) NOT NULL,
        Ticket NVARCHAR(60) NULL,
        Exitoso BIT NOT NULL,
        CodigoRespuesta NVARCHAR(10) NULL,
        Mensaje NVARCHAR(2000) NULL,
        FechaRegistro DATETIME2(3) NOT NULL CONSTRAINT DF_EnvioSunat_FechaRegistro DEFAULT (SYSUTCDATETIME()),
        UsuarioRegistro NVARCHAR(128) NOT NULL CONSTRAINT FK_EnvioSunat_Usuario REFERENCES dbo.AspNetUsers(Id),
        CONSTRAINT CK_EnvioSunat_Operacion CHECK (Operacion IN (N'SEND_BILL', N'SEND_SUMMARY', N'GET_STATUS'))
    );
    CREATE INDEX IX_EnvioSunat_Comprobante ON dbo.EnvioSunat(ComprobanteId);
END;
