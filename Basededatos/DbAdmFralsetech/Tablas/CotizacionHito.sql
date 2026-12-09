-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Hitos de pago de la cotización (por ejemplo 50 / 30 / 20 %). Suman 100 % cuando existen.
-- =============================================
IF OBJECT_ID(N'dbo.CotizacionHito', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CotizacionHito
    (
        CotizacionHitoId BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_CotizacionHito PRIMARY KEY,
        CotizacionId BIGINT NOT NULL CONSTRAINT FK_CotizacionHito_Cotizacion REFERENCES dbo.Cotizacion(CotizacionId),
        Orden SMALLINT NOT NULL,
        Descripcion NVARCHAR(250) NOT NULL,
        Porcentaje DECIMAL(5,2) NOT NULL,
        ComprobanteId BIGINT NULL,
        CONSTRAINT CK_CotizacionHito_Porcentaje CHECK (Porcentaje > 0 AND Porcentaje <= 100)
    );
    CREATE UNIQUE INDEX UX_CotizacionHito_Orden ON dbo.CotizacionHito(CotizacionId, Orden);
END;
