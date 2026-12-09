-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Series de comprobantes electrónicos y su último correlativo.
-- =============================================
IF OBJECT_ID(N'dbo.SerieComprobante', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.SerieComprobante
    (
        Tipo CHAR(2) NOT NULL CONSTRAINT FK_SerieComprobante_Tipo REFERENCES dbo.CatSunatTipoComprobante(Codigo),
        Serie NVARCHAR(4) NOT NULL,
        UltimoNumero BIGINT NOT NULL CONSTRAINT DF_SerieComprobante_UltimoNumero DEFAULT (0),
        Activo BIT NOT NULL CONSTRAINT DF_SerieComprobante_Activo DEFAULT (1),
        FechaRegistro DATETIME2(3) NOT NULL CONSTRAINT DF_SerieComprobante_FechaRegistro DEFAULT (SYSUTCDATETIME()),
        UsuarioRegistro NVARCHAR(128) NOT NULL CONSTRAINT FK_SerieComprobante_Usuario REFERENCES dbo.AspNetUsers(Id),
        CONSTRAINT PK_SerieComprobante PRIMARY KEY (Tipo, Serie),
        CONSTRAINT CK_SerieComprobante_Numero CHECK (UltimoNumero BETWEEN 0 AND 99999999)
    );
END;
