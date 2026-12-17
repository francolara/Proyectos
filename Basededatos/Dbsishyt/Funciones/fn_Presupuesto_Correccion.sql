-- Firma: FRANCO LARA | Create date: 17/12/2026 | Centraliza la elegibilidad, la ejecución automática y el efecto previsto sobre las series.
USE [SistemaWebHYT];
GO
CREATE OR ALTER FUNCTION dbo.fn_Presupuesto_Correccion(@PresupuestoId BIGINT, @RevisionId BIGINT)
RETURNS TABLE
AS
RETURN
(
    SELECT destino.TipoAtencion AS TipoDestino,
        dbo.fn_Presupuesto_NumeroSerie(destino.TipoAtencion,
            NULLIF(destino.Ultimo,9223372036854775807)+1) AS NumeroDestino,
        CONVERT(BIT,CASE WHEN p.NumeroPresupuesto=dbo.fn_Presupuesto_NumeroSerie(p.TipoAtencion,origen.Ultimo)
            THEN 1 ELSE 0 END) AS LiberaNumero,
        CONVERT(BIT,CASE WHEN EXISTS (SELECT 1 FROM dbo.CostoProveedorPresupuesto AS costo
            WHERE costo.PresupuestoId=p.PresupuestoId) THEN 0 ELSE 1 END) AS PuedeEliminar,
        e.EjecucionId AS EjecucionAutomaticaId
    FROM dbo.Presupuesto AS p
    INNER JOIN dbo.PresupuestoRevision AS r ON r.PresupuestoId=p.PresupuestoId AND r.RevisionId=@RevisionId
    INNER JOIN dbo.PresupuestoCorrelativoSerie AS origen ON origen.TipoAtencion=p.TipoAtencion
    INNER JOIN dbo.PresupuestoCorrelativoSerie AS destino ON destino.TipoAtencion<>p.TipoAtencion
    LEFT JOIN dbo.Ejecucion AS e ON e.PresupuestoId=p.PresupuestoId
    WHERE p.PresupuestoId=@PresupuestoId AND p.FechaEliminacion IS NULL AND r.Estado=N'BORRADOR'
        AND NOT EXISTS (SELECT 1 FROM dbo.PresupuestoRevision AS otra WHERE otra.PresupuestoId=p.PresupuestoId
            AND (otra.NumeroRevision>r.NumeroRevision OR otra.FechaEnvio IS NOT NULL OR otra.Estado<>N'BORRADOR'))
        AND NOT EXISTS (SELECT 1 FROM dbo.GuiaConformidad AS guia WHERE guia.PresupuestoId=p.PresupuestoId)
        AND NOT EXISTS (SELECT 1 FROM dbo.OrdenCompraCliente AS oc WHERE oc.PresupuestoId=p.PresupuestoId)
        AND NOT EXISTS (SELECT 1 FROM dbo.ComprobanteHYTPresupuesto AS vinculo WHERE vinculo.PresupuestoId=p.PresupuestoId)
        AND (e.EjecucionId IS NULL OR (p.TipoAtencion=N'EMERGENCIA' AND EXISTS
            (SELECT 1 FROM dbo.EventoAuditoria AS evento WHERE evento.Entidad=N'Ejecucion'
                AND evento.RegistroId=CONVERT(NVARCHAR(100),e.EjecucionId) AND evento.Accion=N'CREAR'
                AND evento.Motivo=N'Registro automático al guardar la cotización de emergencia.')))
);
GO
