-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Auditoría inmutable de eventos.
-- =============================================
IF OBJECT_ID(N'dbo.EventoAuditoria', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.EventoAuditoria
    (
        EventoId BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_EventoAuditoria PRIMARY KEY,
        CorrelacionId UNIQUEIDENTIFIER NOT NULL,
        Entidad NVARCHAR(80) NOT NULL,
        RegistroId NVARCHAR(100) NOT NULL,
        Accion NVARCHAR(60) NOT NULL,
        EstadoAnterior NVARCHAR(40) NULL,
        EstadoNuevo NVARCHAR(40) NULL,
        UsuarioId NVARCHAR(128) NOT NULL CONSTRAINT FK_EventoAuditoria_Usuario REFERENCES dbo.AspNetUsers(Id),
        FechaRegistro DATETIME2(3) NOT NULL CONSTRAINT DF_EventoAuditoria_FechaRegistro DEFAULT (SYSUTCDATETIME()),
        FechaEvento DATETIME2(3) NULL,
        Motivo NVARCHAR(1000) NULL,
        CambiosJson NVARCHAR(MAX) NULL,
        CONSTRAINT CK_EventoAuditoria_CambiosJson CHECK (CambiosJson IS NULL OR ISJSON(CambiosJson) = 1)
    );
    CREATE INDEX IX_EventoAuditoria_Registro ON dbo.EventoAuditoria(Entidad, RegistroId, FechaRegistro DESC);
    CREATE INDEX IX_EventoAuditoria_Fecha ON dbo.EventoAuditoria(FechaRegistro DESC);
END;
GO
CREATE OR ALTER TRIGGER dbo.tr_EventoAuditoria_Inmutable
ON dbo.EventoAuditoria
INSTEAD OF UPDATE, DELETE
AS
BEGIN
    SET NOCOUNT ON;
    THROW 51009, N'El historial de auditoría es inmutable.', 1;
END;
