-- =============================================
-- Author:        FRANCO LARA
-- Create date:   04/12/2026
-- Description:   Define dbo.ProgramacionVacacionesHYT con los periodos de vacaciones programados por trabajador,
--                su estado (programada, tomada o anulada), el motivo de anulacion y la salida de vacaciones generada.
-- =============================================
USE [SistemaWebHYT];
GO
SET NOCOUNT ON;
IF OBJECT_ID(N'dbo.ProgramacionVacacionesHYT', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.ProgramacionVacacionesHYT
    (
        ProgramacionVacacionesId BIGINT IDENTITY NOT NULL CONSTRAINT PK_ProgramacionVacacionesHYT PRIMARY KEY,
        TrabajadorId BIGINT NOT NULL CONSTRAINT FK_ProgramacionVacaciones_Trabajador REFERENCES dbo.TrabajadorHYT(TrabajadorId),
        FechaInicio DATE NOT NULL,
        FechaFin DATE NOT NULL,
        Observacion NVARCHAR(300) NULL,
        Estado VARCHAR(10) NOT NULL CONSTRAINT DF_ProgramacionVacaciones_Estado DEFAULT ('PROGRAMADA')
            CONSTRAINT CK_ProgramacionVacaciones_Estado CHECK (Estado IN ('PROGRAMADA', 'TOMADA', 'ANULADA')),
        FechaAnulacion DATETIME2(3) NULL,
        MotivoAnulacion NVARCHAR(300) NULL,
        VacacionesId BIGINT NULL CONSTRAINT FK_ProgramacionVacaciones_Vacaciones REFERENCES dbo.VacacionesHYT(VacacionesId),
        VersionFila ROWVERSION NOT NULL,
        CONSTRAINT CK_ProgramacionVacaciones_Fechas CHECK (FechaFin >= FechaInicio),
        CONSTRAINT CK_ProgramacionVacaciones_EstadoDatos CHECK (
            (Estado = 'PROGRAMADA' AND FechaAnulacion IS NULL AND MotivoAnulacion IS NULL AND VacacionesId IS NULL)
            OR (Estado = 'TOMADA' AND FechaAnulacion IS NULL AND MotivoAnulacion IS NULL AND VacacionesId IS NOT NULL)
            OR (Estado = 'ANULADA' AND FechaAnulacion IS NOT NULL AND LEN(TRIM(MotivoAnulacion)) > 0 AND VacacionesId IS NULL))
    );
END;
GO
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_ProgramacionVacaciones_TrabajadorFecha'
               AND object_id = OBJECT_ID(N'dbo.ProgramacionVacacionesHYT'))
    CREATE INDEX IX_ProgramacionVacaciones_TrabajadorFecha
        ON dbo.ProgramacionVacacionesHYT (TrabajadorId, FechaInicio) INCLUDE (FechaFin, Estado);
GO
