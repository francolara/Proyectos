-- Firma: FRANCO LARA | Create date: 02/12/2026 | Clasifica el avance de la OC por su ejecución, confirmación y referencia de facturación vigente.
USE [SistemaWebHYT];
GO
CREATE OR ALTER FUNCTION dbo.fn_OrdenCompraCliente_Estado
(
    @EstadoOC NVARCHAR(40), @EstadoEjecucion NVARCHAR(40), @FechaTermino DATE,
    @ConfirmacionId BIGINT, @ReferenciaId BIGINT
)
RETURNS TABLE
AS
RETURN
(
    SELECT CONVERT(NVARCHAR(20),CASE
        WHEN @EstadoOC=N'CANCELADA' THEN N'CANCELADA'
        WHEN @ReferenciaId IS NOT NULL THEN N'FACTURADO'
        WHEN @ConfirmacionId IS NOT NULL THEN N'CONFIRMADO'
        WHEN @EstadoEjecucion<>N'CANCELADA' AND (@FechaTermino IS NOT NULL OR @EstadoEjecucion=N'TERMINADA') THEN N'EJECUTADO'
        ELSE N'REGISTRADA'
    END) AS Estado
);
GO
