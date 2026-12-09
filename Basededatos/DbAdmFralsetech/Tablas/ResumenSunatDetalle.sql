-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Comprobantes incluidos en cada resumen diario o comunicación de baja (estado 1 = adicionar, 3 = anular).
-- =============================================
IF OBJECT_ID(N'dbo.ResumenSunatDetalle', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.ResumenSunatDetalle
    (
        ResumenSunatDetalleId BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_ResumenSunatDetalle PRIMARY KEY,
        ResumenSunatId BIGINT NOT NULL CONSTRAINT FK_ResumenSunatDetalle_Resumen REFERENCES dbo.ResumenSunat(ResumenSunatId),
        Linea SMALLINT NOT NULL,
        ComprobanteId BIGINT NOT NULL CONSTRAINT FK_ResumenSunatDetalle_Comprobante REFERENCES dbo.Comprobante(ComprobanteId),
        CodigoEstado CHAR(1) NOT NULL,
        Motivo NVARCHAR(100) NULL,
        CONSTRAINT CK_ResumenSunatDetalle_Estado CHECK (CodigoEstado IN ('1', '2', '3'))
    );
    CREATE UNIQUE INDEX UX_ResumenSunatDetalle_Linea ON dbo.ResumenSunatDetalle(ResumenSunatId, Linea);
END;
