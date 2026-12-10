-- Firma: FRANCO LARA | Create date: 09/12/2026 | Calcula Aceptada con envío registrado y OC vigente del cliente.
-- Firma: FRANCO LARA | Create date: 04/12/2026 | Una guía previa al envío mantiene Registrado hasta indicar la fecha, preservando aceptaciones históricas.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Determina el estado comercial a partir de los documentos vigentes y del envío registrado. Incluye el marcado manual vigente de la OC como fuente de facturación.
USE [SistemaWebHYT];
GO
CREATE OR ALTER FUNCTION dbo.fn_Presupuesto_Estado(@PresupuestoId BIGINT,@Estado NVARCHAR(20),@FechaEnvio DATE)
RETURNS TABLE
AS
RETURN
(
    SELECT CONVERT(NVARCHAR(20),CASE
        WHEN EXISTS (
            SELECT 1 FROM dbo.ReferenciaComprobanteExterno AS referencia
            WHERE referencia.OrdenCompraId=oc.OrdenCompraId AND referencia.Vigente=1 AND referencia.ComprobanteId IS NULL
        ) OR EXISTS (
            SELECT 1 FROM dbo.ComprobanteHYTPresupuesto AS vinculo
            CROSS APPLY dbo.fn_ComprobanteHYT_FacturaVigente(vinculo.ComprobanteId) AS factura
            WHERE vinculo.PresupuestoId=@PresupuestoId
        ) OR EXISTS (
            SELECT 1 FROM dbo.OrdenCompraCliente AS oc
            INNER JOIN dbo.ComprobanteHYT AS comprobante ON comprobante.OrdenCompraId=oc.OrdenCompraId
            CROSS APPLY dbo.fn_ComprobanteHYT_FacturaVigente(comprobante.ComprobanteId) AS factura
            WHERE oc.PresupuestoId=@PresupuestoId
        ) THEN N'FACTURADA'
        WHEN @Estado IN (N'CANCELADO',N'RECHAZADO',N'VENCIDO') THEN N'CANCELADO'
        WHEN guia.GuiaId IS NOT NULL AND confirmacion.ConfirmacionId IS NOT NULL THEN N'LISTA_FACTURAR'
        WHEN @FechaEnvio IS NOT NULL AND oc.OrdenCompraId IS NOT NULL THEN N'APROBADO'
        WHEN @FechaEnvio IS NOT NULL THEN N'ENVIADO'
        ELSE N'BORRADOR'
    END) AS Estado
    FROM (VALUES (1)) AS origen(Registro)
    LEFT JOIN dbo.OrdenCompraCliente AS oc ON oc.PresupuestoId=@PresupuestoId AND oc.Estado<>N'CANCELADA'
    LEFT JOIN dbo.GuiaConformidad AS guia ON guia.PresupuestoId=@PresupuestoId AND guia.Estado<>N'ANULADA'
        AND (@FechaEnvio IS NOT NULL OR @Estado=N'APROBADO')
    LEFT JOIN dbo.ConfirmacionFacturacion AS confirmacion ON confirmacion.OrdenCompraId=oc.OrdenCompraId AND confirmacion.Vigente=1
);
GO
