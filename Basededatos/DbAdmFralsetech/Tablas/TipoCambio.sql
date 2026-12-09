-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Tipo de cambio diario USD/PEN (compra y venta).
-- =============================================
IF OBJECT_ID(N'dbo.TipoCambio', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.TipoCambio
    (
        TipoCambioId BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_TipoCambio PRIMARY KEY,
        Fecha DATE NOT NULL,
        Compra DECIMAL(10,4) NOT NULL,
        Venta DECIMAL(10,4) NOT NULL,
        Fuente NVARCHAR(60) NULL,
        FechaRegistro DATETIME2(3) NOT NULL CONSTRAINT DF_TipoCambio_FechaRegistro DEFAULT (SYSUTCDATETIME()),
        UsuarioRegistro NVARCHAR(128) NOT NULL CONSTRAINT FK_TipoCambio_UsuarioRegistro REFERENCES dbo.AspNetUsers(Id),
        FechaActualizacion DATETIME2(3) NULL,
        UsuarioActualizacion NVARCHAR(128) NULL CONSTRAINT FK_TipoCambio_UsuarioActualizacion REFERENCES dbo.AspNetUsers(Id),
        VersionFila ROWVERSION NOT NULL,
        CONSTRAINT CK_TipoCambio_Valores CHECK (Compra > 0 AND Venta > 0)
    );
    CREATE UNIQUE INDEX UX_TipoCambio_Fecha ON dbo.TipoCambio(Fecha);
END;
