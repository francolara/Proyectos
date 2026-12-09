-- =============================================
-- Author:        FRANCO LARA
-- Create date:   08/12/2026
-- Description:   Panel de inicio: tipo de cambio, embudo de cotizaciones, facturación del mes y de los últimos 6 meses,
--                pendientes SUNAT, próximas acciones y alertas de configuración. Cada bloque respeta el permiso del usuario
--                (sin permiso devuelve NULL en ese bloque).
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Inicio_Resumen
    @UsuarioId NVARCHAR(128)
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        DECLARE @Hoy DATE = CONVERT(DATE, SYSDATETIMEOFFSET() AT TIME ZONE N'SA Pacific Standard Time');
        DECLARE @InicioMes DATE = DATEFROMPARTS(YEAR(@Hoy), MONTH(@Hoy), 1);
        DECLARE @Desde6 DATE = DATEADD(MONTH, -5, @InicioMes);
        DECLARE @VerCotizaciones BIT = dbo.fn_AdmPermiso(@UsuarioId, N'COTIZACIONES.CONSULTAR'),
            @VerComprobantes BIT = dbo.fn_AdmPermiso(@UsuarioId, N'COMPROBANTES.CONSULTAR'),
            @VerTipoCambio BIT = dbo.fn_AdmPermiso(@UsuarioId, N'TIPO_CAMBIO.CONSULTAR'),
            @VerConfiguracion BIT = dbo.fn_AdmPermiso(@UsuarioId, N'CONFIGURACION.CONSULTAR');

        SELECT (SELECT @Hoy AS Hoy, usuario.Nombres AS Nombre,
            -- Tipo de cambio más reciente.
            JSON_QUERY(CASE WHEN @VerTipoCambio = 1 THEN (SELECT TOP (1) cambio.Fecha, cambio.Compra, cambio.Venta
                FROM dbo.TipoCambio AS cambio WHERE cambio.Fecha <= @Hoy ORDER BY cambio.Fecha DESC FOR JSON PATH, WITHOUT_ARRAY_WRAPPER) END) AS TipoCambio,
            -- Embudo de cotizaciones vigentes (última versión).
            JSON_QUERY(CASE WHEN @VerCotizaciones = 1 THEN (SELECT
                    ISNULL(SUM(CASE WHEN estado.Efectivo = N'BORRADOR' THEN 1 ELSE 0 END), 0) AS Borradores,
                    ISNULL(SUM(CASE WHEN estado.Efectivo = N'ENVIADA' THEN 1 ELSE 0 END), 0) AS Enviadas,
                    ISNULL(SUM(CASE WHEN estado.Efectivo = N'ENVIADA' AND c.Moneda = N'PEN' THEN c.Total ELSE 0 END), 0) AS EnviadasPen,
                    ISNULL(SUM(CASE WHEN estado.Efectivo = N'ENVIADA' AND c.Moneda = N'USD' THEN c.Total ELSE 0 END), 0) AS EnviadasUsd,
                    ISNULL(SUM(CASE WHEN estado.Efectivo = N'ENVIADA' AND estado.Vence <= DATEADD(DAY, 3, @Hoy) THEN 1 ELSE 0 END), 0) AS PorVencer,
                    ISNULL(SUM(CASE WHEN estado.Efectivo = N'ACEPTADA' THEN 1 ELSE 0 END), 0) AS Aceptadas,
                    ISNULL(SUM(CASE WHEN estado.Efectivo = N'ACEPTADA' AND c.Moneda = N'PEN' THEN c.Total ELSE 0 END), 0) AS AceptadasPen,
                    ISNULL(SUM(CASE WHEN estado.Efectivo = N'ACEPTADA' AND c.Moneda = N'USD' THEN c.Total ELSE 0 END), 0) AS AceptadasUsd,
                    ISNULL(SUM(CASE WHEN estado.Efectivo = N'FACTURADA' AND c.FechaActualizacion >= @InicioMes THEN 1 ELSE 0 END), 0) AS FacturadasMes
                FROM dbo.Cotizacion AS c
                CROSS APPLY (SELECT DATEADD(DAY, c.ValidezDias, c.FechaEmision) AS Vence,
                    CASE WHEN c.Estado = N'ENVIADA' AND DATEADD(DAY, c.ValidezDias, c.FechaEmision) < @Hoy THEN N'VENCIDA' ELSE c.Estado END AS Efectivo) AS estado
                WHERE c.Vigente = 1 FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES) END) AS Cotizaciones,
            -- Próximas acciones comerciales: aceptadas por facturar y enviadas que vencen pronto.
            JSON_QUERY(CASE WHEN @VerCotizaciones = 1 THEN (SELECT TOP (6) c.CotizacionId AS Id, c.Numero, c.Version, c.Asunto, c.Moneda, c.Total,
                    COALESCE(cliente.RazonSocial, CONCAT(cliente.Nombres, N' ', cliente.Apellidos)) AS Cliente,
                    estado.Efectivo AS Estado, estado.Vence
                FROM dbo.Cotizacion AS c
                INNER JOIN dbo.Cliente AS cliente ON cliente.ClienteId = c.ClienteId
                CROSS APPLY (SELECT DATEADD(DAY, c.ValidezDias, c.FechaEmision) AS Vence,
                    CASE WHEN c.Estado = N'ENVIADA' AND DATEADD(DAY, c.ValidezDias, c.FechaEmision) < @Hoy THEN N'VENCIDA' ELSE c.Estado END AS Efectivo) AS estado
                WHERE c.Vigente = 1 AND (estado.Efectivo = N'ACEPTADA' OR (estado.Efectivo = N'ENVIADA' AND estado.Vence <= DATEADD(DAY, 7, @Hoy)))
                ORDER BY CASE estado.Efectivo WHEN N'ACEPTADA' THEN 0 ELSE 1 END, estado.Vence, c.CotizacionId
                FOR JSON PATH) END) AS Acciones,
            -- Facturación del mes (facturas y boletas menos notas de crédito, en su moneda).
            JSON_QUERY(CASE WHEN @VerComprobantes = 1 THEN (SELECT
                    ISNULL(SUM(CASE WHEN f.Moneda = N'PEN' THEN f.Signo * f.Total ELSE 0 END), 0) AS MesPen,
                    ISNULL(SUM(CASE WHEN f.Moneda = N'USD' THEN f.Signo * f.Total ELSE 0 END), 0) AS MesUsd,
                    ISNULL(SUM(CASE WHEN f.Signo = 1 THEN 1 ELSE 0 END), 0) AS MesDocumentos
                FROM (SELECT comprobante.Moneda, comprobante.Total, CASE WHEN comprobante.TipoComprobante = '07' THEN -1 ELSE 1 END AS Signo
                    FROM dbo.Comprobante AS comprobante
                    WHERE comprobante.Estado NOT IN (N'BORRADOR', N'ANULADO', N'RECHAZADO') AND comprobante.FechaEmision >= @InicioMes) AS f
                FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES) END) AS Facturacion,
            -- Últimos 6 meses expresados en soles (USD al tipo de cambio del comprobante).
            JSON_QUERY(CASE WHEN @VerComprobantes = 1 THEN (SELECT meses.Mes,
                    ISNULL((SELECT SUM(CASE WHEN comprobante.TipoComprobante = '07' THEN -1 ELSE 1 END
                            * comprobante.Total * CASE WHEN comprobante.Moneda = N'USD' THEN ISNULL(comprobante.TipoCambio, 1) ELSE 1 END)
                        FROM dbo.Comprobante AS comprobante
                        WHERE comprobante.Estado NOT IN (N'BORRADOR', N'ANULADO', N'RECHAZADO')
                          AND comprobante.FechaEmision >= meses.Mes AND comprobante.FechaEmision < DATEADD(MONTH, 1, meses.Mes)), 0) AS TotalPen
                FROM (VALUES (0), (1), (2), (3), (4), (5)) AS n(Indice)
                CROSS APPLY (SELECT DATEADD(MONTH, n.Indice, @Desde6) AS Mes) AS meses
                ORDER BY meses.Mes FOR JSON PATH) END) AS Meses,
            -- Pendientes con SUNAT.
            JSON_QUERY(CASE WHEN @VerComprobantes = 1 THEN (SELECT
                    ISNULL(SUM(CASE WHEN comprobante.Estado = N'EMITIDO' AND LEFT(comprobante.Serie, 1) = N'F' THEN 1 ELSE 0 END), 0) AS FacturasPorEnviar,
                    ISNULL(SUM(CASE WHEN comprobante.Estado = N'EMITIDO' AND LEFT(comprobante.Serie, 1) = N'B' AND ISNULL(comprobante.EstadoSunat, N'PENDIENTE') IN (N'PENDIENTE', N'ERROR') THEN 1 ELSE 0 END), 0) AS BoletasSinResumen,
                    MIN(CASE WHEN comprobante.Estado = N'EMITIDO' AND LEFT(comprobante.Serie, 1) = N'B' AND ISNULL(comprobante.EstadoSunat, N'PENDIENTE') IN (N'PENDIENTE', N'ERROR') THEN comprobante.FechaEmision END) AS BoletaMasAntigua,
                    ISNULL(SUM(CASE WHEN comprobante.EstadoSunat = N'ERROR' THEN 1 ELSE 0 END), 0) AS ConError,
                    ISNULL(SUM(CASE WHEN comprobante.Estado = N'RECHAZADO' THEN 1 ELSE 0 END), 0) AS Rechazados,
                    ISNULL(SUM(CASE WHEN comprobante.Estado = N'BAJA_PENDIENTE' THEN 1 ELSE 0 END), 0) AS BajasPendientes,
                    ISNULL(SUM(CASE WHEN comprobante.Estado = N'BORRADOR' THEN 1 ELSE 0 END), 0) AS Borradores,
                    (SELECT COUNT(1) FROM dbo.ResumenSunat AS resumen WHERE resumen.Estado = N'ENVIADO') AS TicketsPorConsultar
                FROM dbo.Comprobante AS comprobante FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES) END) AS Sunat,
            -- Últimos comprobantes.
            JSON_QUERY(CASE WHEN @VerComprobantes = 1 THEN (SELECT TOP (5) comprobante.ComprobanteId AS Id, comprobante.TipoComprobante AS Tipo, comprobante.Serie,
                    comprobante.Numero, comprobante.FechaEmision AS Fecha, comprobante.ClienteNombre AS Cliente, comprobante.Moneda, comprobante.Total,
                    comprobante.Estado, comprobante.EstadoSunat
                FROM dbo.Comprobante AS comprobante ORDER BY comprobante.ComprobanteId DESC FOR JSON PATH) END) AS Recientes,
            -- Datos de la empresa que faltan completar.
            JSON_QUERY(CASE WHEN @VerConfiguracion = 1 THEN (SELECT empresa.Ruc, empresa.AmbienteSunat AS Ambiente,
                    CONVERT(BIT, CASE WHEN empresa.CuentaDetraccion IS NULL THEN 0 ELSE 1 END) AS TieneCuentaDetraccion,
                    CONVERT(BIT, CASE WHEN empresa.CuentasBancarias IS NULL THEN 0 ELSE 1 END) AS TieneCuentasBancarias,
                    CONVERT(BIT, CASE WHEN empresa.CodigoUbigeo IS NULL OR empresa.Direccion IS NULL THEN 0 ELSE 1 END) AS TieneDireccion
                FROM dbo.ConfiguracionEmpresa AS empresa WHERE empresa.Id = 1 FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES) END) AS Empresa
        FROM dbo.AspNetUsers AS usuario WHERE usuario.Id = @UsuarioId
        FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES) AS Datos;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
