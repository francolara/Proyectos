-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Secciones de texto de la cotización: alcance, entregables, cronograma, supuestos y exclusiones, garantía y soporte.
-- =============================================
IF OBJECT_ID(N'dbo.CotizacionSeccion', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CotizacionSeccion
    (
        CotizacionSeccionId BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_CotizacionSeccion PRIMARY KEY,
        CotizacionId BIGINT NOT NULL CONSTRAINT FK_CotizacionSeccion_Cotizacion REFERENCES dbo.Cotizacion(CotizacionId),
        Orden SMALLINT NOT NULL,
        Titulo NVARCHAR(150) NOT NULL,
        Contenido NVARCHAR(4000) NOT NULL
    );
    CREATE UNIQUE INDEX UX_CotizacionSeccion_Orden ON dbo.CotizacionSeccion(CotizacionId, Orden);
END;
