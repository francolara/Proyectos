-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Ítems de cada versión de cotización. Los opcionales no suman al total.
-- =============================================
IF OBJECT_ID(N'dbo.CotizacionItem', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CotizacionItem
    (
        CotizacionItemId BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_CotizacionItem PRIMARY KEY,
        CotizacionId BIGINT NOT NULL CONSTRAINT FK_CotizacionItem_Cotizacion REFERENCES dbo.Cotizacion(CotizacionId),
        Orden SMALLINT NOT NULL,
        Seccion NVARCHAR(150) NULL,
        ProductoId BIGINT NULL CONSTRAINT FK_CotizacionItem_Producto REFERENCES dbo.ProductoServicio(ProductoId),
        Descripcion NVARCHAR(250) NOT NULL,
        DescripcionLarga NVARCHAR(4000) NULL,
        Modalidad NVARCHAR(10) NOT NULL,
        Cantidad DECIMAL(14,4) NOT NULL,
        UnidadMedida NVARCHAR(3) NOT NULL CONSTRAINT FK_CotizacionItem_Unidad REFERENCES dbo.CatSunatUnidadMedida(Codigo),
        PrecioUnitario DECIMAL(14,4) NOT NULL,
        Importe DECIMAL(14,2) NOT NULL,
        AfectacionIGV CHAR(2) NOT NULL CONSTRAINT FK_CotizacionItem_Afectacion REFERENCES dbo.CatSunatAfectacionIGV(Codigo),
        CodigoDetraccion CHAR(3) NULL CONSTRAINT FK_CotizacionItem_Detraccion REFERENCES dbo.CatSunatDetraccion(Codigo),
        Opcional BIT NOT NULL CONSTRAINT DF_CotizacionItem_Opcional DEFAULT (0),
        CONSTRAINT CK_CotizacionItem_Modalidad CHECK (Modalidad IN (N'FIJO', N'HORA', N'MENSUAL')),
        CONSTRAINT CK_CotizacionItem_Montos CHECK (Cantidad > 0 AND PrecioUnitario >= 0 AND Importe >= 0)
    );
    CREATE UNIQUE INDEX UX_CotizacionItem_Orden ON dbo.CotizacionItem(CotizacionId, Orden);
END;
