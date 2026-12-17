-- Firma: FRANCO LARA | Create date: 17/12/2026 | Excluye los presupuestos eliminados.
-- Firma: FRANCO LARA | Create date: 09/12/2026 | Permite conservar la base del sueldo original para ajustes previsionales semanales y mensuales.
-- Firma: FRANCO LARA | Create date: 24/11/2026 | Guarda importes de CTS y Gratificaciones; la cuenta CTS se administra en el maestro y el correlativo se asigna por serie.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   09/11/2026
-- Description:   Guarda ajustes detallados y calcula los acumulados.
-- =============================================
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   10/11/2026
-- Description:   Bloquea la edición tras confirmar el pago y guarda abonos y cargos por concepto y conserva la base mensual de porcentajes quincenales cuando corresponde.
-- =============================================
-- Firma: FRANCO LARA | Create date: 11/11/2026 | Incorpora trabajadores elegibles sin eliminar los ya guardados y persiste su selección para el pago.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_PlanPagoHYT_Guardar
    @UsuarioId NVARCHAR(128),
    @Frecuencia VARCHAR(10),
    @Desde DATE,
    @VersionFila BINARY(8),
    @Filas NVARCHAR(MAX)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId, N'PAGOS_PERSONAL.EDITAR') = 0
            THROW 51000, N'No tiene permiso para guardar la planificacion.', 1;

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

        IF COALESCE(ISJSON(@Filas, ARRAY), 0) <> 1
            THROW 51000, N'La planificacion no es valida.', 1;

        DECLARE @Datos TABLE (TrabajadorId BIGINT PRIMARY KEY, Base DECIMAL(20,4), MinutosExtra INT,
                              ImporteExtra DECIMAL(20,4), Descuento DECIMAL(20,4), Ajustes NVARCHAR(MAX), Incluido BIT NOT NULL);
        INSERT INTO @Datos (TrabajadorId, Base, MinutosExtra, ImporteExtra, Descuento, Ajustes, Incluido)
        SELECT fila.TrabajadorId, fila.Base, fila.MinutosExtra, fila.ImporteExtra, fila.Descuento, fila.Ajustes,
            COALESCE(fila.Incluido, 1)
        FROM OPENJSON(@Filas) WITH (TrabajadorId BIGINT, Base DECIMAL(20,4), MinutosExtra INT,
            ImporteExtra DECIMAL(20,4), Descuento DECIMAL(20,4), Ajustes NVARCHAR(MAX) AS JSON, Incluido BIT) AS fila;
        IF EXISTS (SELECT 1 FROM @Datos AS fila WHERE fila.Ajustes IS NOT NULL AND ISJSON(fila.Ajustes, ARRAY) <> 1)
            THROW 51000, N'Los ajustes del periodo no son validos.', 1;

        IF @Beneficio=1 AND EXISTS (SELECT 1 FROM @Datos AS fila
            WHERE fila.MinutosExtra<>0 OR fila.ImporteExtra<>0 OR fila.Descuento<>0
                OR EXISTS (SELECT 1 FROM OPENJSON(fila.Ajustes)))
            THROW 51000, N'Ingrese el importe final del beneficio por trabajador.', 1;

        DECLARE @Ajustes TABLE (Orden INT IDENTITY(1,1), TrabajadorId BIGINT, Tipo VARCHAR(10), Fecha DATE, Presupuesto NVARCHAR(40),
            Concepto NVARCHAR(300), Horas INT, Importe DECIMAL(20,4), ConceptoId BIGINT, Porcentaje DECIMAL(7,4), BasePorcentaje DECIMAL(18,2));
        INSERT INTO @Ajustes (TrabajadorId, Tipo, Fecha, Presupuesto, Concepto, Horas, Importe, ConceptoId, Porcentaje, BasePorcentaje)
        SELECT fila.TrabajadorId, ajuste.Tipo, ajuste.Fecha, NULLIF(TRIM(ajuste.Presupuesto), N''),
               COALESCE(NULLIF(TRIM(ajuste.Concepto), N''), concepto.Nombre), ajuste.Horas, ajuste.Importe,
               ajuste.ConceptoId, ajuste.Porcentaje, ajuste.BasePorcentaje
        FROM @Datos AS fila CROSS APPLY OPENJSON(fila.Ajustes)
        WITH (Tipo VARCHAR(10), Fecha DATE, Presupuesto NVARCHAR(40), Concepto NVARCHAR(300),
              Horas INT, Importe DECIMAL(20,4), ConceptoId BIGINT, Porcentaje DECIMAL(7,4), BasePorcentaje DECIMAL(18,2)) AS ajuste
        LEFT JOIN dbo.ConceptoPlanillaHYT AS concepto ON concepto.ConceptoId=ajuste.ConceptoId;

        UPDATE ajuste SET Importe=ROUND(COALESCE(ajuste.BasePorcentaje,fila.Base)*ajuste.Porcentaje/100,2)
        FROM @Ajustes AS ajuste INNER JOIN @Datos AS fila ON fila.TrabajadorId=ajuste.TrabajadorId
        WHERE ajuste.Porcentaje BETWEEN 0 AND 100 AND ajuste.ConceptoId IS NOT NULL;

        IF EXISTS (
            SELECT 1 FROM @Ajustes AS ajuste
            WHERE ajuste.Tipo IS NULL OR ajuste.Tipo NOT IN ('EXTRA', 'ABONO', 'DESCUENTO')
               OR ajuste.Fecha IS NULL OR ajuste.Fecha NOT BETWEEN @Desde AND @Hasta
               OR ajuste.Horas IS NULL OR (ajuste.Tipo = 'EXTRA' AND ajuste.Horas NOT BETWEEN 1 AND 24)
               OR (ajuste.Tipo IN ('ABONO','DESCUENTO') AND (ajuste.Horas<>0 OR ajuste.Concepto IS NULL))
               OR (ajuste.Tipo='ABONO' AND ajuste.ConceptoId IS NULL)
               OR (ajuste.Tipo='EXTRA' AND ajuste.ConceptoId IS NOT NULL)
               OR (ajuste.Porcentaje IS NOT NULL AND (ajuste.ConceptoId IS NULL OR ajuste.Porcentaje NOT BETWEEN 0 AND 100))
               OR (ajuste.BasePorcentaje IS NOT NULL AND (ajuste.BasePorcentaje<0 OR ajuste.ConceptoId IS NULL
                   OR (NOT (@Frecuencia='QUINCENAL' AND DAY(@Desde)=16)
                       AND NOT (@Frecuencia IN ('SEMANAL','MENSUAL') AND EXISTS (
                           SELECT 1 FROM dbo.ConceptoPlanillaHYT AS previsional
                           WHERE previsional.ConceptoId=ajuste.ConceptoId AND previsional.Regimen IS NOT NULL)))))
               OR (ajuste.ConceptoId IS NOT NULL AND NOT EXISTS (
                   SELECT 1 FROM dbo.ConceptoPlanillaHYT AS concepto WHERE concepto.ConceptoId=ajuste.ConceptoId))
               OR (ajuste.Presupuesto IS NULL AND ajuste.Concepto IS NULL)
               OR ajuste.Importe IS NULL OR ajuste.Importe < 0 OR ajuste.Importe <> ROUND(ajuste.Importe, 2)
               OR (ajuste.Tipo = 'DESCUENTO' AND ajuste.Importe = 0 AND ajuste.ConceptoId IS NULL)
               OR (ajuste.Presupuesto IS NOT NULL AND NOT EXISTS (
                   SELECT 1 FROM dbo.Presupuesto AS presupuesto
                   WHERE presupuesto.FechaEliminacion IS NULL AND (presupuesto.NumeroPresupuesto = ajuste.Presupuesto OR presupuesto.NumeroInterno = ajuste.Presupuesto))))
            THROW 51000, N'Revise fecha, presupuesto, concepto, horas e importe de los ajustes.', 1;

        UPDATE fila SET MinutosExtra = COALESCE(totales.Horas, 0) * 60,
            ImporteExtra = COALESCE(totales.Extra, 0), Descuento = COALESCE(totales.Descuento, 0),
            Ajustes = COALESCE((SELECT ajuste.Tipo,ajuste.Fecha,ajuste.Presupuesto,ajuste.Concepto,
                ajuste.Horas,ajuste.Importe,ajuste.ConceptoId,ajuste.Porcentaje,ajuste.BasePorcentaje
                FROM @Ajustes AS ajuste WHERE ajuste.TrabajadorId=fila.TrabajadorId ORDER BY ajuste.Orden FOR JSON PATH),N'[]')
        FROM @Datos AS fila
        OUTER APPLY (
            SELECT SUM(CASE WHEN ajuste.Tipo = 'EXTRA' THEN ajuste.Horas ELSE 0 END) AS Horas,
                   SUM(CASE WHEN ajuste.Tipo IN ('EXTRA','ABONO') THEN ajuste.Importe ELSE 0 END) AS Extra,
                   SUM(CASE WHEN ajuste.Tipo = 'DESCUENTO' THEN ajuste.Importe ELSE 0 END) AS Descuento
            FROM @Ajustes AS ajuste WHERE ajuste.TrabajadorId = fila.TrabajadorId
        ) AS totales
        WHERE fila.Ajustes IS NOT NULL;

        IF NOT EXISTS (SELECT 1 FROM @Datos) OR EXISTS (
            SELECT 1 FROM @Datos AS fila
            WHERE fila.Base IS NULL OR fila.ImporteExtra IS NULL OR fila.Descuento IS NULL OR fila.MinutosExtra IS NULL
               OR fila.Base < 0 OR fila.ImporteExtra < 0 OR fila.Descuento < 0 OR fila.MinutosExtra < 0
               OR fila.Descuento > fila.Base + fila.ImporteExtra
               OR fila.Base <> ROUND(fila.Base, 2) OR fila.ImporteExtra <> ROUND(fila.ImporteExtra, 2)
               OR fila.Descuento <> ROUND(fila.Descuento, 2))
            THROW 51000, N'Revise los importes y minutos de la planificacion.', 1;

        BEGIN TRANSACTION;
        DECLARE @Serie VARCHAR(10) = CASE WHEN @Frecuencia IN ('CTS','GRATIF') THEN @Frecuencia ELSE 'PLANILLA' END;
        DECLARE @Recurso NVARCHAR(255) = CONCAT(N'HYT:PlanPago:Correlativo:', @Serie);
        DECLARE @Bloqueo INT;
        EXEC @Bloqueo=sys.sp_getapplock @Resource=@Recurso,@LockMode=N'Exclusive',@LockOwner=N'Transaction',@LockTimeout=10000;
        IF @Bloqueo<0
            THROW 51000,N'No se pudo reservar el correlativo de la planificacion. Reintente.',1;
        DECLARE @PlanId BIGINT, @Actual BINARY(8), @FechaPago DATE;
        SELECT @PlanId = periodo.PlanId, @Actual = periodo.VersionFila, @FechaPago = periodo.FechaPago
        FROM dbo.PlanPagoHYT AS periodo WITH (UPDLOCK, HOLDLOCK)
        WHERE periodo.Frecuencia = @Frecuencia AND periodo.Desde = @Desde;
        IF @FechaPago IS NOT NULL
            THROW 51000, N'La planificacion ya esta pagada y cerrada.', 1;
        IF @Actual IS DISTINCT FROM @VersionFila
            THROW 51000, N'La planificacion cambio. Vuelva a abrirla.', 1;

        IF EXISTS (
            SELECT 1 FROM @Ajustes AS ajuste
            INNER JOIN dbo.ConceptoPlanillaHYT AS concepto WITH (HOLDLOCK) ON concepto.ConceptoId=ajuste.ConceptoId
            WHERE (concepto.Activo=0 OR ajuste.Tipo<>CASE WHEN concepto.Naturaleza='ABONO' THEN 'ABONO' ELSE 'DESCUENTO' END)
                AND NOT EXISTS (
                    SELECT 1 FROM dbo.PlanPagoDetalleHYT AS detalle
                    CROSS APPLY OPENJSON(detalle.Ajustes) WITH (ConceptoId BIGINT,Tipo VARCHAR(10)) AS guardado
                    WHERE detalle.PlanId=@PlanId AND detalle.TrabajadorId=ajuste.TrabajadorId
                        AND guardado.ConceptoId=ajuste.ConceptoId AND guardado.Tipo=ajuste.Tipo))
            THROW 51000,N'Un concepto ya no está disponible para ese tipo de ajuste.',1;

        IF EXISTS (
            SELECT detalle.TrabajadorId FROM dbo.PlanPagoDetalleHYT AS detalle WHERE detalle.PlanId = @PlanId
            EXCEPT SELECT fila.TrabajadorId FROM @Datos AS fila)
            THROW 51000, N'El detalle no coincide con la planificacion guardada.', 1;

        IF EXISTS (
            SELECT 1 FROM @Datos AS fila
            LEFT JOIN dbo.TrabajadorHYT AS trabajador WITH (HOLDLOCK) ON trabajador.TrabajadorId = fila.TrabajadorId
            LEFT JOIN dbo.PlanPagoDetalleHYT AS detalle ON detalle.PlanId = @PlanId AND detalle.TrabajadorId = fila.TrabajadorId
            WHERE (detalle.TrabajadorId IS NULL OR (@Beneficio=1 AND fila.Incluido=1))
                AND (trabajador.TrabajadorId IS NULL OR NOT ((@Beneficio=0 AND trabajador.Activo=1 AND trabajador.FrecuenciaPago=@Frecuencia AND trabajador.FechaIngreso<=@Hasta) OR (@Beneficio=1 AND trabajador.Tipo='PLANILLA' AND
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
                  AND (cese.FechaReingreso IS NULL OR cese.FechaReingreso>@Hasta))))))
            THROW 51000, N'El personal del periodo cambio. Vuelva a consultarlo.', 1;

        IF @PlanId IS NULL
        BEGIN
            DECLARE @Numero BIGINT;
            SELECT @Numero=COALESCE(MAX(periodo.NumeroPlan),0)+1 FROM dbo.PlanPagoHYT AS periodo WHERE periodo.SeriePlan=@Serie;
            INSERT INTO dbo.PlanPagoHYT (Frecuencia, Desde, Hasta, SeriePlan, NumeroPlan)
            VALUES (@Frecuencia, @Desde, @Hasta, @Serie, @Numero);
            SET @PlanId = SCOPE_IDENTITY();
        END
        ELSE
        BEGIN
            UPDATE detalle SET Base = fila.Base, MinutosExtra = fila.MinutosExtra,
                ImporteExtra = fila.ImporteExtra, Descuento = fila.Descuento, Ajustes = fila.Ajustes, Incluido = fila.Incluido
            FROM dbo.PlanPagoDetalleHYT AS detalle INNER JOIN @Datos AS fila ON fila.TrabajadorId = detalle.TrabajadorId
            WHERE detalle.PlanId = @PlanId;
            UPDATE dbo.PlanPagoHYT SET Hasta = @Hasta WHERE PlanId = @PlanId;
        END;

        INSERT INTO dbo.PlanPagoDetalleHYT (PlanId, TrabajadorId, Nombre, Tipo, Base, MinutosExtra, ImporteExtra, Descuento, Ajustes, Incluido)
        SELECT @PlanId, fila.TrabajadorId, trabajador.NombreCompleto, trabajador.Tipo,
               fila.Base, fila.MinutosExtra, fila.ImporteExtra, fila.Descuento, fila.Ajustes, fila.Incluido
        FROM @Datos AS fila INNER JOIN dbo.TrabajadorHYT AS trabajador ON trabajador.TrabajadorId = fila.TrabajadorId
        WHERE NOT EXISTS (SELECT 1 FROM dbo.PlanPagoDetalleHYT AS detalle
            WHERE detalle.PlanId = @PlanId AND detalle.TrabajadorId = fila.TrabajadorId);

        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @PlanId);
        DECLARE @CorrelacionId UNIQUEIDENTIFIER = NEWID();
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'PlanPagoHYT', @RegistroId, N'GUARDAR';
        COMMIT TRANSACTION;
        SELECT @PlanId AS PlanId;
    END TRY
    BEGIN CATCH
        IF XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
GO
