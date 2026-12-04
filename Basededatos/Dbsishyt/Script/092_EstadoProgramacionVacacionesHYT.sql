-- Firma: FRANCO LARA | Create date: 04/12/2026 | Agrega estado, anulacion con motivo y vinculo a la salida de vacaciones en la programacion de vacaciones ya creada.
USE [SistemaWebHYT];
GO
IF COL_LENGTH(N'dbo.ProgramacionVacacionesHYT', N'Estado') IS NULL
    ALTER TABLE dbo.ProgramacionVacacionesHYT ADD Estado VARCHAR(10) NOT NULL
        CONSTRAINT DF_ProgramacionVacaciones_Estado DEFAULT ('PROGRAMADA');
IF COL_LENGTH(N'dbo.ProgramacionVacacionesHYT', N'FechaAnulacion') IS NULL
    ALTER TABLE dbo.ProgramacionVacacionesHYT ADD FechaAnulacion DATETIME2(3) NULL;
IF COL_LENGTH(N'dbo.ProgramacionVacacionesHYT', N'MotivoAnulacion') IS NULL
    ALTER TABLE dbo.ProgramacionVacacionesHYT ADD MotivoAnulacion NVARCHAR(300) NULL;
IF COL_LENGTH(N'dbo.ProgramacionVacacionesHYT', N'VacacionesId') IS NULL
    ALTER TABLE dbo.ProgramacionVacacionesHYT ADD VacacionesId BIGINT NULL;
GO
IF OBJECT_ID(N'dbo.CK_ProgramacionVacaciones_Estado', N'C') IS NULL
    ALTER TABLE dbo.ProgramacionVacacionesHYT WITH CHECK ADD CONSTRAINT CK_ProgramacionVacaciones_Estado
        CHECK (Estado IN ('PROGRAMADA', 'TOMADA', 'ANULADA'));
IF OBJECT_ID(N'dbo.FK_ProgramacionVacaciones_Vacaciones', N'F') IS NULL
    ALTER TABLE dbo.ProgramacionVacacionesHYT WITH CHECK ADD CONSTRAINT FK_ProgramacionVacaciones_Vacaciones
        FOREIGN KEY (VacacionesId) REFERENCES dbo.VacacionesHYT(VacacionesId);
IF OBJECT_ID(N'dbo.CK_ProgramacionVacaciones_EstadoDatos', N'C') IS NULL
    ALTER TABLE dbo.ProgramacionVacacionesHYT WITH CHECK ADD CONSTRAINT CK_ProgramacionVacaciones_EstadoDatos CHECK (
        (Estado = 'PROGRAMADA' AND FechaAnulacion IS NULL AND MotivoAnulacion IS NULL AND VacacionesId IS NULL)
        OR (Estado = 'TOMADA' AND FechaAnulacion IS NULL AND MotivoAnulacion IS NULL AND VacacionesId IS NOT NULL)
        OR (Estado = 'ANULADA' AND FechaAnulacion IS NOT NULL AND LEN(TRIM(MotivoAnulacion)) > 0 AND VacacionesId IS NULL));
GO
IF EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_ProgramacionVacaciones_TrabajadorFecha'
           AND object_id = OBJECT_ID(N'dbo.ProgramacionVacacionesHYT'))
   AND NOT EXISTS (
        SELECT 1 FROM sys.index_columns AS indice
        INNER JOIN sys.columns AS columna ON columna.object_id = indice.object_id AND columna.column_id = indice.column_id
        INNER JOIN sys.indexes AS ix ON ix.object_id = indice.object_id AND ix.index_id = indice.index_id
        WHERE ix.name = N'IX_ProgramacionVacaciones_TrabajadorFecha' AND columna.name = N'Estado')
    CREATE INDEX IX_ProgramacionVacaciones_TrabajadorFecha
        ON dbo.ProgramacionVacacionesHYT (TrabajadorId, FechaInicio) INCLUDE (FechaFin, Estado)
        WITH (DROP_EXISTING = ON);
GO
