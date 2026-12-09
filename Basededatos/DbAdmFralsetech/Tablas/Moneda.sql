-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Monedas de cotización y facturación (catálogo SUNAT 02).
-- =============================================
IF OBJECT_ID(N'dbo.Moneda', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.Moneda
    (
        Codigo NVARCHAR(3) NOT NULL CONSTRAINT PK_Moneda PRIMARY KEY,
        Nombre NVARCHAR(40) NOT NULL,
        Simbolo NVARCHAR(5) NOT NULL,
        NombreLetras NVARCHAR(40) NOT NULL
    );
END;
