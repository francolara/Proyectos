-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Vigencias de la tasa de IGV, sin solapamiento.
-- =============================================
IF OBJECT_ID(N'dbo.TasaIGV', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.TasaIGV
    (
        FechaDesde DATE NOT NULL CONSTRAINT PK_TasaIGV PRIMARY KEY,
        FechaHasta DATE NULL,
        Valor DECIMAL(9,6) NOT NULL,
        CONSTRAINT CK_TasaIGV_Valor CHECK (Valor >= 0 AND Valor < 1),
        CONSTRAINT CK_TasaIGV_Fechas CHECK (FechaHasta IS NULL OR FechaHasta > FechaDesde)
    );
END;
GO
CREATE OR ALTER TRIGGER dbo.tr_TasaIGV_SinSolapamiento
ON dbo.TasaIGV
AFTER INSERT, UPDATE
AS
BEGIN
    SET NOCOUNT ON;
    IF EXISTS
    (
        SELECT 1 FROM dbo.TasaIGV AS primera WITH (UPDLOCK, HOLDLOCK)
        INNER JOIN dbo.TasaIGV AS segunda WITH (UPDLOCK, HOLDLOCK)
            ON primera.FechaDesde < segunda.FechaDesde
            AND (primera.FechaHasta IS NULL OR segunda.FechaDesde < primera.FechaHasta)
    )
        THROW 51010, N'Las vigencias de IGV no pueden solaparse.', 1;
END;
