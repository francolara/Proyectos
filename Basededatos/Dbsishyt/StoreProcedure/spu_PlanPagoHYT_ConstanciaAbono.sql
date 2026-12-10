-- Firma: FRANCO LARA | Create date: 10/12/2026 | Consulta un solo abono confirmado y devuelve únicamente el final de la cuenta.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_PlanPagoHYT_ConstanciaAbono
    @UsuarioId NVARCHAR(128),
    @PlanId BIGINT,
    @TrabajadorId BIGINT
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId, N'PAGOS_PERSONAL.CONSULTAR')=0
            THROW 51000, N'No tiene permiso para consultar la planificación.', 1;

        SELECT (
            SELECT CONVERT(BIT, CASE WHEN periodo.FechaPago IS NOT NULL AND pago.MovimientoId IS NOT NULL
                AND detalle.Incluido=1 THEN 1 ELSE 0 END) AS Pagado,
                detalle.Nombre AS Trabajador, trabajador.Documento, periodo.Desde, periodo.Hasta,
                periodo.FechaPago, COALESCE(pago.Importe,detalle.Base+detalle.ImporteExtra-detalle.Descuento) AS Importe,
                pago.MonedaCodigo AS Moneda, periodo.ReferenciaPago AS Operacion, periodo.NumeroPlan,
                CASE WHEN detalle.AbonoCapturado=1 THEN detalle.BancoAbono
                    WHEN historico.Verificable=1 THEN NULLIF(TRIM(trabajador.Banco), N'') END AS Banco,
                CASE WHEN detalle.AbonoCapturado=1 THEN detalle.CuentaAbonoUltimos4
                    WHEN historico.Verificable=1 AND LEN(cuenta.Normalizada)>=4
                        AND RIGHT(cuenta.Normalizada,4) COLLATE Latin1_General_100_BIN2 NOT LIKE N'%[^0-9]%'
                        THEN RIGHT(cuenta.Normalizada,4) END AS CuentaUltimos4,
                empresa.RazonSocial, empresa.Ruc
            FROM dbo.PlanPagoHYT AS periodo
            INNER JOIN dbo.PlanPagoDetalleHYT AS detalle ON detalle.PlanId=periodo.PlanId
            INNER JOIN dbo.TrabajadorHYT AS trabajador ON trabajador.TrabajadorId=detalle.TrabajadorId
            LEFT JOIN dbo.ConfiguracionHYT AS empresa ON empresa.Id=1
            OUTER APPLY (
                SELECT TOP (1) movimiento.MovimientoId, movimiento.Importe, movimiento.MonedaCodigo, movimiento.FechaRegistro
                FROM dbo.MovimientoPersonalHYT AS movimiento
                WHERE movimiento.TrabajadorId=detalle.TrabajadorId AND movimiento.Concepto='PAGO'
                    AND movimiento.Descripcion=CONCAT(N'Planificacion de Planilla #', periodo.PlanId)
                    AND movimiento.Frecuencia=periodo.Frecuencia
                    AND movimiento.PeriodoDesde=periodo.Desde AND movimiento.PeriodoHasta=periodo.Hasta
                ORDER BY movimiento.MovimientoId DESC
            ) AS pago
            CROSS APPLY (VALUES (CASE WHEN trabajador.CuentaInterbancaria IS NOT NULL
                AND TRIM(trabajador.Banco) COLLATE Latin1_General_100_CI_AI NOT IN
                    (N'BCP',N'Banco de Crédito',N'Banco de Crédito del Perú',N'Banco de Crédito del Perú (BCP)')
                THEN trabajador.CuentaInterbancaria ELSE trabajador.NumeroCuenta END)) AS destino(Cuenta)
            CROSS APPLY (VALUES (REPLACE(REPLACE(TRIM(destino.Cuenta), N' ', N''), N'-', N''))) AS cuenta(Normalizada)
            CROSS APPLY (VALUES (CASE WHEN detalle.AbonoCapturado=0 AND pago.FechaRegistro IS NOT NULL
                AND NOT EXISTS (
                    SELECT 1 FROM dbo.EventoAuditoria AS evento
                    WHERE evento.Entidad=N'TrabajadorHYT' AND evento.RegistroId=CONVERT(NVARCHAR(100),detalle.TrabajadorId)
                        AND evento.FechaRegistro>=pago.FechaRegistro
                        AND (TRY_CONVERT(BIT, JSON_VALUE(evento.CambiosJson,N'$.ActualizoCuenta'))=1
                            OR TRY_CONVERT(BIT, JSON_VALUE(evento.CambiosJson,N'$.ActualizoCCI'))=1)
                ) THEN 1 ELSE 0 END)) AS historico(Verificable)
            WHERE periodo.PlanId=@PlanId AND detalle.TrabajadorId=@TrabajadorId
                AND periodo.Frecuencia IN ('SEMANAL','QUINCENAL','MENSUAL')
            FOR JSON PATH, WITHOUT_ARRAY_WRAPPER
        ) AS Datos;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(), @ErrorSeverity=ERROR_SEVERITY(), @ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
GO
GRANT EXECUTE ON OBJECT::dbo.spu_PlanPagoHYT_ConstanciaAbono TO hyt_app_executor;
GO
