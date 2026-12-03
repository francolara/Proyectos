-- Firma: FRANCO LARA | Create date: 02/12/2026 | Conserva la fecha de envío por revisión y recupera los envíos históricos auditados.
USE [SistemaWebHYT];
GO
IF COL_LENGTH(N'dbo.PresupuestoRevision',N'FechaEnvio') IS NULL
    ALTER TABLE dbo.PresupuestoRevision ADD FechaEnvio DATE NULL;
GO
UPDATE revision SET FechaEnvio=envio.FechaEnvio
FROM dbo.PresupuestoRevision AS revision
CROSS APPLY (
    SELECT TOP (1) CONVERT(DATE,evento.FechaEvento) AS FechaEnvio
    FROM dbo.EventoAuditoria AS evento
    WHERE evento.Entidad=N'PresupuestoRevision' AND evento.RegistroId=CONVERT(NVARCHAR(100),revision.RevisionId)
        AND evento.Accion=N'CAMBIAR_ESTADO' AND evento.EstadoNuevo=N'ENVIADO' AND evento.FechaEvento IS NOT NULL
    ORDER BY evento.EventoId DESC
) AS envio
WHERE revision.FechaEnvio IS NULL;
GO
