-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Cuotas de pago de los comprobantes al crédito (suman el monto neto pendiente de pago).
-- =============================================
IF OBJECT_ID(N'dbo.ComprobanteCuota', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.ComprobanteCuota
    (
        ComprobanteCuotaId BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_ComprobanteCuota PRIMARY KEY,
        ComprobanteId BIGINT NOT NULL CONSTRAINT FK_ComprobanteCuota_Comprobante REFERENCES dbo.Comprobante(ComprobanteId),
        Numero SMALLINT NOT NULL,
        FechaVencimiento DATE NOT NULL,
        Monto DECIMAL(14,2) NOT NULL,
        CONSTRAINT CK_ComprobanteCuota_Monto CHECK (Monto > 0)
    );
    CREATE UNIQUE INDEX UX_ComprobanteCuota_Numero ON dbo.ComprobanteCuota(ComprobanteId, Numero);
END;
