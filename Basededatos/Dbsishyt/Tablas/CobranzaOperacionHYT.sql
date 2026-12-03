-- Firma: FRANCO LARA | Create date: 02/12/2026 | Registra la fecha, medio y referencia de cada cobro.
USE [SistemaWebHYT];
GO
IF OBJECT_ID(N'dbo.CobranzaOperacionHYT', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CobranzaOperacionHYT
    (
        CobranzaId BIGINT IDENTITY CONSTRAINT PK_CobranzaOperacionHYT PRIMARY KEY,
        OperacionId UNIQUEIDENTIFIER NOT NULL CONSTRAINT UQ_CobranzaOperacionHYT_Idempotencia UNIQUE,
        Huella VARBINARY(32) NOT NULL,
        ClienteId BIGINT NOT NULL REFERENCES dbo.Cliente(ClienteId),
        Moneda NVARCHAR(3) NOT NULL REFERENCES dbo.Moneda(Codigo),
        Fecha DATE NOT NULL,
        Medio VARCHAR(20) NOT NULL CHECK (Medio IN ('TRANSFERENCIA','DEPOSITO','CHEQUE','EFECTIVO','OTRO')),
        Referencia NVARCHAR(100) NOT NULL,
        UsuarioRegistro NVARCHAR(128) NOT NULL REFERENCES dbo.AspNetUsers(Id),
        FechaRegistro DATETIME2(3) NOT NULL DEFAULT SYSUTCDATETIME(),
        CONSTRAINT UQ_CobranzaOperacionHYT_Referencia UNIQUE (ClienteId,Moneda,Fecha,Medio,Referencia)
    );
END;
GO