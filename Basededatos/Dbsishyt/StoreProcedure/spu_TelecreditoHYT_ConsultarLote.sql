-- Firma: FRANCO LARA | Create date: 10/11/2026 | Lee exclusivamente los abonos de un subtipo en una planificación pendiente y vigente.
-- Firma: FRANCO LARA | Create date: 11/11/2026 | Exporta el número principal de documento de la ficha y exige guardar las incorporaciones pendientes. Exporta solo los trabajadores incluidos.
-- Firma: FRANCO LARA | Create date: 24/11/2026 | Exporta Gratificaciones como Haberes y CTS usando el banco y la cuenta CTS del maestro y el RUC de la empresa.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_TelecreditoHYT_ConsultarLote
    @UsuarioId NVARCHAR(128), @PlanId BIGINT, @VersionFila BINARY(8), @Tipo VARCHAR(10)
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,N'PAGOS_PERSONAL.CONSULTAR')=0
            OR dbo.fn_HYTPermiso(@UsuarioId,N'PAGOS_PERSONAL.EDITAR')=0
            OR dbo.fn_HYTPermiso(@UsuarioId,N'TRABAJADORES.CUENTA')=0
            THROW 51000,N'No tiene permiso para exportar archivos de abono.',1;
        IF @Tipo IS NULL OR @Tipo NOT IN ('PLANILLA','EXTERNO','GRATIF','CTS')
            THROW 51000,N'Selecciona Planilla, Honorarios o Gratificaciones.',1;
        IF EXISTS (
            SELECT 1 FROM dbo.PlanPagoHYT AS periodo
            INNER JOIN dbo.TrabajadorHYT AS trabajador ON ((@Tipo NOT IN ('GRATIF','CTS') AND trabajador.Activo=1 AND trabajador.FrecuenciaPago=periodo.Frecuencia
                AND trabajador.FechaIngreso<=periodo.Hasta)
                OR (@Tipo IN ('GRATIF','CTS') AND periodo.Frecuencia=@Tipo AND trabajador.Tipo='PLANILLA' AND
            (trabajador.FechaIngreso<=periodo.Hasta OR EXISTS (
                SELECT 1 FROM dbo.CeseTrabajadorHYT AS cese
                WHERE cese.TrabajadorId=trabajador.TrabajadorId AND cese.UltimoDiaTrabajado>=periodo.Hasta
                  AND cese.FechaReingreso<=trabajador.FechaIngreso))
            AND (trabajador.Activo=1 OR EXISTS (
                SELECT 1 FROM dbo.CeseTrabajadorHYT AS cese
                WHERE cese.TrabajadorId=trabajador.TrabajadorId AND cese.UltimoDiaTrabajado>=periodo.Hasta))
            AND NOT EXISTS (
                SELECT 1 FROM dbo.CeseTrabajadorHYT AS cese
                WHERE cese.TrabajadorId=trabajador.TrabajadorId AND cese.UltimoDiaTrabajado<periodo.Hasta
                  AND (cese.FechaReingreso IS NULL OR cese.FechaReingreso>periodo.Hasta))))
            WHERE periodo.PlanId=@PlanId AND periodo.VersionFila=@VersionFila AND periodo.FechaPago IS NULL
                AND NOT EXISTS (SELECT 1 FROM dbo.PlanPagoDetalleHYT AS detalle
                    WHERE detalle.PlanId=periodo.PlanId AND detalle.TrabajadorId=trabajador.TrabajadorId))
            THROW 51000,N'Guarde la planificación para incorporar a los trabajadores pendientes antes de exportar.',1;

        IF @Tipo IN ('GRATIF','CTS') AND EXISTS (
            SELECT 1 FROM dbo.PlanPagoHYT AS periodo
            INNER JOIN dbo.PlanPagoDetalleHYT AS detalle ON detalle.PlanId=periodo.PlanId AND detalle.Incluido=1
            INNER JOIN dbo.TrabajadorHYT AS trabajador ON trabajador.TrabajadorId=detalle.TrabajadorId
            WHERE periodo.PlanId=@PlanId AND periodo.VersionFila=@VersionFila AND periodo.Frecuencia=@Tipo
                AND NOT (trabajador.Tipo='PLANILLA' AND
            (trabajador.FechaIngreso<=periodo.Hasta OR EXISTS (
                SELECT 1 FROM dbo.CeseTrabajadorHYT AS cese
                WHERE cese.TrabajadorId=trabajador.TrabajadorId AND cese.UltimoDiaTrabajado>=periodo.Hasta
                  AND cese.FechaReingreso<=trabajador.FechaIngreso))
            AND (trabajador.Activo=1 OR EXISTS (
                SELECT 1 FROM dbo.CeseTrabajadorHYT AS cese
                WHERE cese.TrabajadorId=trabajador.TrabajadorId AND cese.UltimoDiaTrabajado>=periodo.Hasta))
            AND NOT EXISTS (
                SELECT 1 FROM dbo.CeseTrabajadorHYT AS cese
                WHERE cese.TrabajadorId=trabajador.TrabajadorId AND cese.UltimoDiaTrabajado<periodo.Hasta
                  AND (cese.FechaReingreso IS NULL OR cese.FechaReingreso>periodo.Hasta))))
            THROW 51000,N'Revise el personal incluido antes de exportar el beneficio.',1;

        DECLARE @Datos NVARCHAR(MAX)=(
            SELECT periodo.PlanId,
                CASE WHEN @Tipo='CTS' THEN (SELECT empresa.Ruc FROM dbo.ConfiguracionHYT AS empresa WHERE empresa.Id=1) END AS Ruc,
                JSON_QUERY((SELECT cuenta.TipoCuenta,cuenta.NumeroCuenta,cuenta.Moneda
                    FROM dbo.TelecreditoHYT AS cuenta WHERE cuenta.Id=1 FOR JSON PATH,WITHOUT_ARRAY_WRAPPER)) AS Cargo,
                JSON_QUERY((SELECT detalle.TrabajadorId,trabajador.NombreCompleto AS Nombre,trabajador.TipoDocumentoBcp AS TipoDocumento,
                    trabajador.Documento,CASE WHEN @Tipo='CTS' THEN trabajador.BancoCts ELSE trabajador.Banco END AS Banco,
                    CASE WHEN @Tipo='CTS' THEN trabajador.CuentaCts ELSE trabajador.NumeroCuenta END AS Cuenta,CASE WHEN @Tipo='CTS' THEN trabajador.CciCts ELSE trabajador.CuentaInterbancaria END AS Cci,
                    trabajador.TipoCuentaBcp AS TipoCuenta,CASE WHEN @Tipo='CTS' THEN 'PEN' ELSE trabajador.MonedaCuentaBcp END AS Moneda,
                    detalle.Base+detalle.ImporteExtra-detalle.Descuento AS Neto,
                    CONVERT(BIT,CASE WHEN EXISTS (
                        SELECT 1 FROM dbo.MovimientoPersonalHYT AS movimiento
                        WHERE movimiento.TrabajadorId=detalle.TrabajadorId AND movimiento.MonedaCodigo=N'PEN'
                            AND ((@Tipo NOT IN ('GRATIF','CTS') AND movimiento.Concepto IN ('REMUNERACION','SERVICIO','DESCUENTO','PAGO'))
                                OR (@Tipo='GRATIF' AND movimiento.Concepto='GRATIFICACION'))
                            AND movimiento.PeriodoDesde<=periodo.Hasta AND movimiento.PeriodoHasta>=periodo.Desde
                    ) THEN 1 ELSE 0 END) AS TieneMovimientos
                    FROM dbo.PlanPagoDetalleHYT AS detalle
                    JOIN dbo.TrabajadorHYT AS trabajador ON trabajador.TrabajadorId=detalle.TrabajadorId
                    WHERE detalle.PlanId=periodo.PlanId AND detalle.Tipo=CASE WHEN @Tipo IN ('GRATIF','CTS') THEN 'PLANILLA' ELSE @Tipo END AND detalle.Incluido=1
                    ORDER BY detalle.TrabajadorId FOR JSON PATH,INCLUDE_NULL_VALUES)) AS Abonos
            FROM dbo.PlanPagoHYT AS periodo WITH (HOLDLOCK)
            WHERE periodo.PlanId=@PlanId AND periodo.VersionFila=@VersionFila AND periodo.FechaPago IS NULL
              AND ((@Tipo IN ('GRATIF','CTS') AND periodo.Frecuencia=@Tipo)
                OR (@Tipo NOT IN ('GRATIF','CTS') AND periodo.Frecuencia IN ('SEMANAL','QUINCENAL','MENSUAL')))
            FOR JSON PATH,WITHOUT_ARRAY_WRAPPER);
        IF @Datos IS NULL OR @Datos=N''
            THROW 51000,N'La planificación cambió o ya está pagada. Vuelve a abrir el período.',1;
        SELECT @Datos;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(), @ErrorSeverity=ERROR_SEVERITY(), @ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO
