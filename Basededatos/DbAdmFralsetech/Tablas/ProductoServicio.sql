-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Productos (bienes) y servicios que se cotizan y facturan, con IGV, precio referencial y detracción.
-- =============================================
IF OBJECT_ID(N'dbo.SecuenciaCodigoProducto', N'SO') IS NULL
    CREATE SEQUENCE dbo.SecuenciaCodigoProducto AS BIGINT START WITH 1 INCREMENT BY 1;
IF OBJECT_ID(N'dbo.ProductoServicio', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.ProductoServicio
    (
        ProductoId BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_ProductoServicio PRIMARY KEY,
        Codigo NVARCHAR(40) NOT NULL,
        Tipo NVARCHAR(10) NOT NULL,
        Descripcion NVARCHAR(250) NOT NULL,
        DescripcionLarga NVARCHAR(4000) NULL,
        UnidadMedida NVARCHAR(3) NOT NULL CONSTRAINT FK_ProductoServicio_Unidad REFERENCES dbo.CatSunatUnidadMedida(Codigo),
        AfectacionIGV CHAR(2) NOT NULL CONSTRAINT FK_ProductoServicio_Afectacion REFERENCES dbo.CatSunatAfectacionIGV(Codigo),
        PrecioReferencial DECIMAL(14,4) NULL,
        Moneda NVARCHAR(3) NOT NULL CONSTRAINT FK_ProductoServicio_Moneda REFERENCES dbo.Moneda(Codigo),
        PrecioIncluyeIGV BIT NOT NULL CONSTRAINT DF_ProductoServicio_PrecioIncluyeIGV DEFAULT (0),
        Modalidad NVARCHAR(10) NOT NULL CONSTRAINT DF_ProductoServicio_Modalidad DEFAULT (N'FIJO'),
        AfectoDetraccion BIT NOT NULL CONSTRAINT DF_ProductoServicio_AfectoDetraccion DEFAULT (0),
        CodigoDetraccion CHAR(3) NULL CONSTRAINT FK_ProductoServicio_Detraccion REFERENCES dbo.CatSunatDetraccion(Codigo),
        Activo BIT NOT NULL CONSTRAINT DF_ProductoServicio_Activo DEFAULT (1),
        FechaRegistro DATETIME2(3) NOT NULL CONSTRAINT DF_ProductoServicio_FechaRegistro DEFAULT (SYSUTCDATETIME()),
        UsuarioRegistro NVARCHAR(128) NOT NULL CONSTRAINT FK_ProductoServicio_UsuarioRegistro REFERENCES dbo.AspNetUsers(Id),
        FechaActualizacion DATETIME2(3) NULL,
        UsuarioActualizacion NVARCHAR(128) NULL CONSTRAINT FK_ProductoServicio_UsuarioActualizacion REFERENCES dbo.AspNetUsers(Id),
        VersionFila ROWVERSION NOT NULL,
        CONSTRAINT CK_ProductoServicio_Tipo CHECK (Tipo IN (N'BIEN', N'SERVICIO')),
        CONSTRAINT CK_ProductoServicio_Modalidad CHECK (Modalidad IN (N'FIJO', N'HORA', N'MENSUAL')),
        CONSTRAINT CK_ProductoServicio_Precio CHECK (PrecioReferencial IS NULL OR PrecioReferencial >= 0),
        CONSTRAINT CK_ProductoServicio_Detraccion CHECK ((AfectoDetraccion = 0 AND CodigoDetraccion IS NULL) OR (AfectoDetraccion = 1 AND CodigoDetraccion IS NOT NULL))
    );
    CREATE UNIQUE INDEX UX_ProductoServicio_Codigo ON dbo.ProductoServicio(Codigo);
END;
