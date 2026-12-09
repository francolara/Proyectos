-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Detalle del comprobante: valor unitario sin IGV, precio con IGV, afectación y montos por línea.
-- =============================================
IF OBJECT_ID(N'dbo.ComprobanteItem', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.ComprobanteItem
    (
        ComprobanteItemId BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_ComprobanteItem PRIMARY KEY,
        ComprobanteId BIGINT NOT NULL CONSTRAINT FK_ComprobanteItem_Comprobante REFERENCES dbo.Comprobante(ComprobanteId),
        Orden SMALLINT NOT NULL,
        ProductoId BIGINT NULL CONSTRAINT FK_ComprobanteItem_Producto REFERENCES dbo.ProductoServicio(ProductoId),
        Codigo NVARCHAR(40) NULL,
        Descripcion NVARCHAR(500) NOT NULL,
        UnidadMedida NVARCHAR(3) NOT NULL CONSTRAINT FK_ComprobanteItem_Unidad REFERENCES dbo.CatSunatUnidadMedida(Codigo),
        Cantidad DECIMAL(14,4) NOT NULL,
        ValorUnitario DECIMAL(18,6) NOT NULL,
        PrecioUnitario DECIMAL(18,6) NOT NULL,
        AfectacionIGV CHAR(2) NOT NULL CONSTRAINT FK_ComprobanteItem_Afectacion REFERENCES dbo.CatSunatAfectacionIGV(Codigo),
        ValorVenta DECIMAL(14,2) NOT NULL,
        Igv DECIMAL(14,2) NOT NULL,
        Importe DECIMAL(14,2) NOT NULL,
        CodigoDetraccion CHAR(3) NULL CONSTRAINT FK_ComprobanteItem_Detraccion REFERENCES dbo.CatSunatDetraccion(Codigo),
        CONSTRAINT CK_ComprobanteItem_Montos CHECK (Cantidad > 0 AND ValorUnitario >= 0 AND ValorVenta >= 0 AND Igv >= 0)
    );
    CREATE UNIQUE INDEX UX_ComprobanteItem_Orden ON dbo.ComprobanteItem(ComprobanteId, Orden);
END;
