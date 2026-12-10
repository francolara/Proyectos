-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Modificado:    FRANCO LARA - 10/12/2026 | Correlativo de cotizaciones sin reinicio anual por defecto.
-- Description:   Configuración del correlativo de cotizaciones (registro único Id = 1).
-- =============================================
IF OBJECT_ID(N'dbo.CotizacionCorrelativo', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CotizacionCorrelativo
    (
        Id TINYINT NOT NULL CONSTRAINT PK_CotizacionCorrelativo PRIMARY KEY CONSTRAINT CK_CotizacionCorrelativo_Unico CHECK (Id = 1),
        Prefijo NVARCHAR(10) NOT NULL CONSTRAINT DF_CotizacionCorrelativo_Prefijo DEFAULT (N'COT'),
        IncluyeAnio BIT NOT NULL CONSTRAINT DF_CotizacionCorrelativo_IncluyeAnio DEFAULT (1),
        ReiniciaAnual BIT NOT NULL CONSTRAINT DF_CotizacionCorrelativo_ReiniciaAnual DEFAULT (0),
        Digitos TINYINT NOT NULL CONSTRAINT DF_CotizacionCorrelativo_Digitos DEFAULT (4),
        Anio SMALLINT NOT NULL,
        Ultimo BIGINT NOT NULL CONSTRAINT DF_CotizacionCorrelativo_Ultimo DEFAULT (0),
        FechaActualizacion DATETIME2(3) NULL,
        UsuarioActualizacion NVARCHAR(128) NULL CONSTRAINT FK_CotizacionCorrelativo_Usuario REFERENCES dbo.AspNetUsers(Id),
        VersionFila ROWVERSION NOT NULL,
        CONSTRAINT CK_CotizacionCorrelativo_Ultimo CHECK (Ultimo >= 0),
        CONSTRAINT CK_CotizacionCorrelativo_Digitos CHECK (Digitos BETWEEN 3 AND 8)
    );
END;
