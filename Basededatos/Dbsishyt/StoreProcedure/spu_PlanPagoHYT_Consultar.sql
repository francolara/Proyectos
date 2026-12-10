-- Firma: FRANCO LARA | Create date: 10/12/2026 | Habilita la constancia de abono y precarga Gratificaciones con el sueldo base mensual y CTS con la mitad de ese sueldo.
-- Firma: FRANCO LARA | Create date: 09/12/2026 | Usa el sueldo total en la precarga ordinaria de planilla y conserva la base previsional.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Precarga la base semanal con la cuarta parte del sueldo mensual.
-- Firma: FRANCO LARA | Create date: 24/11/2026 | Admite evidencia de pago y periodos semestrales de CTS y Gratificaciones.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   09/11/2026
-- Description:   Consulta ajustes y datos bancarios autorizados del reporte.
-- =============================================
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   10/11/2026
-- Description:   Incluye la confirmación de pago y precarga conceptos habituales, divide la base quincenal y aplica asignación familiar y pensiones en la segunda quincena. Devuelve banco y cuenta a usuarios autorizados en el listado y muestra el CCI en abonos interbancarios.
-- =============================================
-- Firma: FRANCO LARA | Create date: 11/11/2026 | Muestra el CCI para abonos fuera de BCP y actualiza el nombre de la ficha en períodos pendientes. Devuelve el cargo actual y precarga trabajadores elegibles que aún no están en una planificación pendiente. Devuelve su inclusión y filtra los excluidos en el reporte.
-- Firma: FRANCO LARA | Create date: 30/11/2026 | Devuelve banco, cuenta y CCI separados en listados e impresiones de beneficios.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_PlanPagoHYT_Consultar
    @UsuarioId NVARCHAR(128),
    @Frecuencia VARCHAR(10),
    @Desde DATE,
    @Reporte BIT = 0
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId, N'PAGOS_PERSONAL.CONSULTAR') = 0
            THROW 51000, N'No tiene permiso para consultar la planificacion.', 1;

        IF @Frecuencia IS NULL OR @Frecuencia NOT IN ('SEMANAL', 'QUINCENAL', 'MENSUAL', 'CTS', 'GRATIF')
           OR @Desde IS NULL OR @Desde > '99991224'
           OR (@Frecuencia = 'SEMANAL' AND DATEDIFF(DAY, '19000101', @Desde) % 7 <> 0)
           OR (@Frecuencia = 'QUINCENAL' AND DAY(@Desde) NOT IN (1,16))
           OR (@Frecuencia = 'MENSUAL' AND DAY(@Desde) <> 1)
           OR (@Frecuencia = 'CTS' AND (DAY(@Desde) <> 1 OR MONTH(@Desde) NOT IN (5,11) OR @Desde >= '99991101'))
           OR (@Frecuencia = 'GRATIF' AND (DAY(@Desde) <> 1 OR MONTH(@Desde) NOT IN (1,7)))
            THROW 51000, N'Seleccione el inicio valido del periodo.', 1;

        DECLARE @Hasta DATE = CASE WHEN @Frecuencia = 'SEMANAL' THEN DATEADD(DAY, 6, @Desde)
            WHEN @Frecuencia = 'QUINCENAL' AND DAY(@Desde) = 1 THEN DATEADD(DAY, 14, @Desde)
            WHEN @Frecuencia IN ('CTS','GRATIF') THEN EOMONTH(@Desde, 5)
            ELSE EOMONTH(@Desde) END;
        DECLARE @Beneficio BIT = CASE WHEN @Frecuencia IN ('CTS','GRATIF') THEN 1 ELSE 0 END;

        DECLARE @Quincena TINYINT=CASE WHEN @Frecuencia='QUINCENAL' THEN CASE DAY(@Desde) WHEN 1 THEN 1 ELSE 2 END END;
        DECLARE @PlanId BIGINT, @NumeroPlan BIGINT, @Version BINARY(8), @FechaPago DATE, @ReferenciaPago NVARCHAR(100),
                @ObservacionPago NVARCHAR(1000), @AdjuntosPago NVARCHAR(MAX);
        SELECT @PlanId = periodo.PlanId, @NumeroPlan = periodo.NumeroPlan, @Version = periodo.VersionFila,
               @FechaPago = periodo.FechaPago, @ReferenciaPago = periodo.ReferenciaPago,
               @ObservacionPago = periodo.ObservacionPago, @AdjuntosPago = periodo.AdjuntosPago
        FROM dbo.PlanPagoHYT AS periodo WHERE periodo.Frecuencia = @Frecuencia AND periodo.Desde = @Desde;

        DECLARE @VerCuenta BIT = CASE WHEN dbo.fn_HYTPermiso(@UsuarioId, N'TRABAJADORES.CUENTA') = 1 THEN 1 ELSE 0 END;
        DECLARE @Filas TABLE (TrabajadorId BIGINT PRIMARY KEY, Nombre NVARCHAR(180), Cargo NVARCHAR(100),
            Tipo VARCHAR(10), Base DECIMAL(18,2), MinutosExtra INT, ImporteExtra DECIMAL(18,2), Descuento DECIMAL(18,2),
            Ajustes NVARCHAR(MAX), SueldoMensual DECIMAL(18,2), Banco NVARCHAR(80), Cuenta NVARCHAR(34), Cci NVARCHAR(34), CuentaCts VARCHAR(34),
            Incluido BIT NOT NULL DEFAULT (1));
        DECLARE @PorIncorporar BIT = 0;
        IF @PlanId IS NOT NULL
        BEGIN
            INSERT INTO @Filas (TrabajadorId, Nombre, Cargo, Tipo, Base, MinutosExtra, ImporteExtra, Descuento,
                Ajustes, SueldoMensual, Banco, Cuenta, Cci, Incluido, CuentaCts)
                SELECT detalle.TrabajadorId,
                       CASE WHEN @FechaPago IS NULL AND trabajador.Nombres IS NOT NULL
                           THEN trabajador.NombreCompleto ELSE detalle.Nombre END AS Nombre,
                       cargo.Nombre AS Cargo, detalle.Tipo, detalle.Base,
                       detalle.MinutosExtra, detalle.ImporteExtra, detalle.Descuento,
                       detalle.Ajustes,
                       CASE WHEN @Quincena=2 THEN COALESCE(trabajador.SueldoMensual,0) END AS SueldoMensual,
                       CASE WHEN @VerCuenta = 1 THEN trabajador.Banco END AS Banco,
                       CASE WHEN @VerCuenta = 1 THEN CASE
                           WHEN @Reporte=0 AND trabajador.CuentaInterbancaria IS NOT NULL
                        AND TRIM(trabajador.Banco) COLLATE Latin1_General_100_CI_AI NOT IN
                            (N'BCP',N'Banco de Crédito',N'Banco de Crédito del Perú',N'Banco de Crédito del Perú (BCP)') THEN trabajador.CuentaInterbancaria
                           ELSE trabajador.NumeroCuenta END END AS Cuenta,
                       CASE WHEN @VerCuenta = 1 AND @Reporte = 1 THEN trabajador.CuentaInterbancaria END AS Cci, detalle.Incluido,
                       CASE WHEN @VerCuenta=1 AND @Frecuencia='CTS' THEN CASE WHEN @FechaPago IS NULL THEN trabajador.CuentaCts ELSE detalle.CuentaCts END END
                FROM dbo.PlanPagoDetalleHYT AS detalle
                INNER JOIN dbo.TrabajadorHYT AS trabajador ON trabajador.TrabajadorId = detalle.TrabajadorId
                LEFT JOIN dbo.CargoTrabajadorHYT AS cargo ON cargo.CargoId = trabajador.CargoId
                WHERE detalle.PlanId = @PlanId AND (@Reporte = 0 OR detalle.Incluido = 1);
        END;

        IF @FechaPago IS NULL AND (@PlanId IS NULL OR @Reporte=0)
        BEGIN
            DECLARE @Trabajadores TABLE (TrabajadorId BIGINT PRIMARY KEY, Nombre NVARCHAR(180), Cargo NVARCHAR(100), Tipo VARCHAR(10),
                Regimen VARCHAR(3), AdministradoraAFP NVARCHAR(100), Sueldo DECIMAL(18,2), Base DECIMAL(18,2),
                BasePrevisional DECIMAL(18,2),
                Banco NVARCHAR(80), Cuenta NVARCHAR(34));
            INSERT INTO @Trabajadores(TrabajadorId,Nombre,Cargo,Tipo,Regimen,AdministradoraAFP,Sueldo,Base,BasePrevisional,Banco,Cuenta)
            SELECT trabajador.TrabajadorId,trabajador.NombreCompleto,cargo.Nombre,trabajador.Tipo,trabajador.RegimenPrevisional,
                trabajador.AdministradoraAFP,sueldo.Mensual,
                CASE WHEN @Frecuencia='GRATIF' THEN sueldo.Mensual
                    WHEN @Frecuencia='CTS' THEN ROUND(sueldo.Mensual/2,2)
                    WHEN @Frecuencia='SEMANAL' THEN ROUND(pago.Mensual/4,2)
                    WHEN @Quincena=1 THEN ROUND(pago.Mensual/2,2)
                    WHEN @Quincena=2 THEN pago.Mensual-ROUND(pago.Mensual/2,2) ELSE pago.Mensual END,
                CASE WHEN trabajador.Tipo='PLANILLA' AND trabajador.SueldoTotalMensual IS NOT NULL
                    THEN CASE @Frecuencia WHEN 'SEMANAL' THEN ROUND(sueldo.Mensual/4,2)
                        WHEN 'MENSUAL' THEN sueldo.Mensual END END,
                CASE WHEN @VerCuenta=1 THEN trabajador.Banco END,
                CASE WHEN @VerCuenta=1 THEN CASE
                    WHEN @Reporte=0 AND trabajador.CuentaInterbancaria IS NOT NULL
                        AND TRIM(trabajador.Banco) COLLATE Latin1_General_100_CI_AI NOT IN
                            (N'BCP',N'Banco de Crédito',N'Banco de Crédito del Perú',N'Banco de Crédito del Perú (BCP)') THEN trabajador.CuentaInterbancaria
                    ELSE trabajador.NumeroCuenta END END
            FROM dbo.TrabajadorHYT AS trabajador
            LEFT JOIN dbo.CargoTrabajadorHYT AS cargo ON cargo.CargoId = trabajador.CargoId
            CROSS APPLY (VALUES(COALESCE(trabajador.SueldoMensual,0))) AS sueldo(Mensual)
            CROSS APPLY (VALUES(COALESCE(CASE WHEN @Beneficio=0 AND trabajador.Tipo='PLANILLA'
                THEN trabajador.SueldoTotalMensual END,sueldo.Mensual))) AS pago(Mensual)
            WHERE ((@Beneficio=0 AND trabajador.Activo=1 AND trabajador.FrecuenciaPago=@Frecuencia AND trabajador.FechaIngreso<=@Hasta) OR (@Beneficio=1 AND trabajador.Tipo='PLANILLA' AND
            (trabajador.FechaIngreso<=@Hasta OR EXISTS (
                SELECT 1 FROM dbo.CeseTrabajadorHYT AS cese
                WHERE cese.TrabajadorId=trabajador.TrabajadorId AND cese.UltimoDiaTrabajado>=@Hasta
                  AND cese.FechaReingreso<=trabajador.FechaIngreso))
            AND (trabajador.Activo=1 OR EXISTS (
                SELECT 1 FROM dbo.CeseTrabajadorHYT AS cese
                WHERE cese.TrabajadorId=trabajador.TrabajadorId AND cese.UltimoDiaTrabajado>=@Hasta))
            AND NOT EXISTS (
                SELECT 1 FROM dbo.CeseTrabajadorHYT AS cese
                WHERE cese.TrabajadorId=trabajador.TrabajadorId AND cese.UltimoDiaTrabajado<@Hasta
                  AND (cese.FechaReingreso IS NULL OR cese.FechaReingreso>@Hasta))))
                AND NOT EXISTS (SELECT 1 FROM @Filas AS guardado WHERE guardado.TrabajadorId=trabajador.TrabajadorId);
            IF @PlanId IS NOT NULL AND @@ROWCOUNT > 0 SET @PorIncorporar = 1;

            DECLARE @Precarga TABLE (TrabajadorId BIGINT, ConceptoId BIGINT, Nombre NVARCHAR(100),
                Tipo VARCHAR(10), Porcentaje DECIMAL(7,4), Importe DECIMAL(18,2), BasePorcentaje DECIMAL(18,2));
            INSERT INTO @Precarga(TrabajadorId,ConceptoId,Nombre,Tipo,Porcentaje,Importe,BasePorcentaje)
            SELECT personal.TrabajadorId,concepto.ConceptoId,concepto.Nombre,
                CASE WHEN concepto.Naturaleza='ABONO' THEN 'ABONO' ELSE 'DESCUENTO' END,
                CASE WHEN concepto.Calculo='PORCENTAJE' THEN tasa.Valor END,
                CASE WHEN concepto.Calculo='PORCENTAJE' THEN
                    ROUND(COALESCE(calculo.BaseMensual,personal.Base)*COALESCE(tasa.Valor,0)/100,2)
                    ELSE COALESCE(concepto.Valor,0) END,
                calculo.BaseMensual
            FROM @Trabajadores AS personal
            CROSS JOIN dbo.ConceptoPlanillaHYT AS concepto
            LEFT JOIN dbo.EntidadPrevisionalHYT AS entidad ON entidad.Regimen=concepto.Regimen
                AND (entidad.Regimen='ONP' OR entidad.Nombre=personal.AdministradoraAFP)
            CROSS APPLY (VALUES(COALESCE(concepto.Valor,entidad.PorcentajeEstimado))) AS tasa(Valor)
            CROSS APPLY (VALUES(CASE WHEN concepto.Calculo='PORCENTAJE' THEN
                CASE WHEN @Quincena=2 AND (concepto.Regimen IS NOT NULL OR concepto.CodigoSistema='ASIGNACION_FAMILIAR')
                    THEN personal.Sueldo WHEN concepto.Regimen IS NOT NULL THEN personal.BasePrevisional END
                END)) AS calculo(BaseMensual)
            WHERE @Beneficio=0 AND concepto.Activo=1
                AND (ISNULL(@Quincena,0)<>1 OR (concepto.Regimen IS NULL AND concepto.CodigoSistema IS NULL))
                AND ((concepto.Regimen=personal.Regimen AND personal.Tipo='PLANILLA')
                    OR EXISTS (SELECT 1 FROM dbo.TrabajadorConceptoHYT AS asignado
                        WHERE asignado.TrabajadorId=personal.TrabajadorId AND asignado.ConceptoId=concepto.ConceptoId));

            INSERT INTO @Filas (TrabajadorId, Nombre, Cargo, Tipo, Base, MinutosExtra, Banco, Cuenta,
                SueldoMensual, ImporteExtra, Descuento, Ajustes)
                SELECT personal.TrabajadorId, personal.Nombre, personal.Cargo, personal.Tipo, personal.Base, 0 AS MinutosExtra,
                       personal.Banco,personal.Cuenta,
                       CASE WHEN @Quincena=2 THEN personal.Sueldo END AS SueldoMensual,
                       COALESCE(totales.Abonos,0) AS ImporteExtra, COALESCE(totales.Cargos,0) AS Descuento,
                       JSON_QUERY((SELECT ajuste.Tipo,@Desde AS Fecha,ajuste.Nombre AS Concepto,
                           0 AS Horas,ajuste.Importe,ajuste.ConceptoId,ajuste.Porcentaje,ajuste.BasePorcentaje
                           FROM @Precarga AS ajuste WHERE ajuste.TrabajadorId=personal.TrabajadorId
                           ORDER BY ajuste.Tipo,ajuste.Nombre FOR JSON PATH)) AS Ajustes
                FROM @Trabajadores AS personal
                OUTER APPLY (
                    SELECT SUM(CASE WHEN ajuste.Tipo='ABONO' THEN ajuste.Importe ELSE 0 END) AS Abonos,
                           SUM(CASE WHEN ajuste.Tipo='DESCUENTO' THEN ajuste.Importe ELSE 0 END) AS Cargos
                    FROM @Precarga AS ajuste WHERE ajuste.TrabajadorId=personal.TrabajadorId
                ) AS totales;
        END;

        SELECT (SELECT @PlanId AS PlanId, @NumeroPlan AS NumeroPlan, @Version AS VersionFila, @Frecuencia AS Frecuencia,
            @Desde AS Desde, @Hasta AS Hasta, @VerCuenta AS VerCuenta,
            @FechaPago AS FechaPago, @ReferenciaPago AS ReferenciaPago, @PorIncorporar AS PorIncorporar,
            @ObservacionPago AS ObservacionPago, JSON_QUERY(@AdjuntosPago) AS AdjuntosPago,
            JSON_QUERY(COALESCE((SELECT fila.TrabajadorId, fila.Nombre, fila.Cargo, fila.Tipo, fila.Base, fila.MinutosExtra,
                fila.ImporteExtra, fila.Descuento, JSON_QUERY(fila.Ajustes) AS Ajustes, fila.SueldoMensual,
                CASE WHEN fila.Tipo='PLANILLA' AND trabajador.SueldoTotalMensual IS NOT NULL
                    THEN CASE @Frecuencia WHEN 'SEMANAL' THEN ROUND(COALESCE(trabajador.SueldoMensual,0)/4,2)
                        WHEN 'MENSUAL' THEN COALESCE(trabajador.SueldoMensual,0) END END AS BasePrevisional,
                CASE WHEN @VerCuenta=1 THEN CASE @Frecuencia
                    WHEN 'CTS' THEN CASE WHEN @FechaPago IS NULL THEN trabajador.BancoCts ELSE destino.BancoCts END
                    WHEN 'GRATIF' THEN trabajador.Banco ELSE fila.Banco END END AS Banco,
                CASE WHEN @VerCuenta=1 THEN CASE @Frecuencia
                    WHEN 'CTS' THEN CASE WHEN @FechaPago IS NULL THEN trabajador.CuentaCts ELSE fila.CuentaCts END
                    WHEN 'GRATIF' THEN trabajador.NumeroCuenta ELSE fila.Cuenta END END AS Cuenta,
                CASE WHEN @VerCuenta=1 THEN CASE @Frecuencia
                    WHEN 'CTS' THEN CASE WHEN @FechaPago IS NULL THEN trabajador.CciCts ELSE destino.CciCts END
                    WHEN 'GRATIF' THEN trabajador.CuentaInterbancaria ELSE fila.Cci END END AS Cci,
                fila.Incluido,
                CONVERT(BIT, CASE WHEN @Beneficio=0 AND @FechaPago IS NOT NULL AND fila.Incluido=1
                    AND EXISTS (SELECT 1 FROM dbo.MovimientoPersonalHYT AS pago
                        WHERE pago.TrabajadorId=fila.TrabajadorId AND pago.Concepto='PAGO'
                            AND pago.Descripcion=CONCAT(N'Planificacion de Planilla #', @PlanId)
                            AND pago.Frecuencia=@Frecuencia AND pago.PeriodoDesde=@Desde AND pago.PeriodoHasta=@Hasta)
                    THEN 1 ELSE 0 END) AS PuedeImprimirConstancia,
                CASE WHEN @VerCuenta=1 AND @Frecuencia='CTS'
                    THEN CASE WHEN @FechaPago IS NULL THEN trabajador.CuentaCts ELSE fila.CuentaCts END END AS CuentaCts,
                CASE WHEN @Beneficio=1 AND trabajador.FechaIngreso<=@Hasta THEN trabajador.FechaIngreso END AS FechaIngreso
                FROM @Filas AS fila
                INNER JOIN dbo.TrabajadorHYT AS trabajador ON trabajador.TrabajadorId=fila.TrabajadorId
                LEFT JOIN dbo.PlanPagoDetalleHYT AS destino ON destino.PlanId=@PlanId AND destino.TrabajadorId=fila.TrabajadorId
                    AND @Frecuencia='CTS' AND @FechaPago IS NOT NULL AND @VerCuenta=1
                ORDER BY fila.Tipo, fila.Nombre, fila.TrabajadorId FOR JSON PATH), N'[]')) AS Filas,
            JSON_QUERY(CASE WHEN @Reporte=0 AND @FechaPago IS NULL THEN (
                SELECT concepto.ConceptoId,concepto.Nombre,concepto.Naturaleza,concepto.Calculo,concepto.Valor,
                    CONVERT(BIT,CASE WHEN @Quincena=2 AND (concepto.Regimen IS NOT NULL OR concepto.CodigoSistema='ASIGNACION_FAMILIAR')
                        THEN 1 ELSE 0 END) AS BaseMensual,
                    CONVERT(BIT,CASE WHEN concepto.Regimen IS NOT NULL THEN 1 ELSE 0 END) AS Previsional
                FROM dbo.ConceptoPlanillaHYT AS concepto WHERE @Beneficio=0 AND concepto.Activo=1
                    AND (ISNULL(@Quincena,0)<>1 OR (concepto.Regimen IS NULL AND concepto.CodigoSistema IS NULL))
                ORDER BY concepto.Nombre FOR JSON PATH) END) AS Conceptos
            FOR JSON PATH, WITHOUT_ARRAY_WRAPPER) AS Datos;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
GO
