-- Firma: FRANCO LARA | Create date: 10/12/2026 | Guarda el banco y los últimos cuatro dígitos de la cuenta de destino al confirmar una planificación ordinaria.
-- Firma: FRANCO LARA | Create date: 24/11/2026 | Admite evidencia de pago y periodos semestrales de CTS y Gratificaciones.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   10/11/2026
-- Description:   Confirma la planificacion y registra sus movimientos de forma atomica.
-- =============================================
-- Firma: FRANCO LARA | Create date: 11/11/2026 | Conserva el nombre completo vigente al cerrar una planificación de trabajadores con nombres y apellidos separados. Exige guardar las incorporaciones pendientes y registra movimientos solo para los incluidos.
-- Firma: FRANCO LARA | Create date: 30/11/2026 | Conserva banco y CCI CTS junto a la cuenta en el detalle pagado.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_PlanPagoHYT_ConfirmarPago
    @UsuarioId NVARCHAR(128),
    @Frecuencia VARCHAR(10),
    @Desde DATE,
    @VersionFila BINARY(8),
    @FechaPago DATE,
    @ReferenciaPago NVARCHAR(100),
    @ObservacionPago NVARCHAR(1000) = NULL,
    @AdjuntosPago NVARCHAR(MAX) = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId, N'PAGOS_PERSONAL.CONSULTAR') = 0
           OR dbo.fn_HYTPermiso(@UsuarioId, N'PAGOS_PERSONAL.EDITAR') = 0
            THROW 51000, N'No tiene permiso para confirmar el pago de planilla.', 1;

        SET @ReferenciaPago = NULLIF(TRIM(@ReferenciaPago), N'');
        DECLARE @Hoy DATE = CONVERT(DATE, DATEADD(HOUR, -5, SYSUTCDATETIME()));
        IF @Desde IS NULL OR @VersionFila IS NULL OR @FechaPago IS NULL
           OR @FechaPago < @Desde OR @FechaPago > @Hoy OR @ReferenciaPago IS NULL
            THROW 51000, N'Revise la fecha y el numero de operacion.', 1;

        SET @ObservacionPago = NULLIF(TRIM(@ObservacionPago), N'');
        IF @AdjuntosPago IS NOT NULL AND ISJSON(@AdjuntosPago, ARRAY) <> 1
            THROW 51000, N'Los documentos del pago no son validos.', 1;

        BEGIN TRANSACTION;
        DECLARE @Bloqueo INT;
        EXEC @Bloqueo = sys.sp_getapplock @Resource = N'HYT.Planillas.Personal',
             @LockMode = 'Exclusive', @LockOwner = 'Transaction', @LockTimeout = 10000;
        IF @Bloqueo < 0
            THROW 51000, N'Planillas esta procesando otra operacion. Vuelva a intentar.', 1;

        DECLARE @PlanId BIGINT, @Actual BINARY(8), @Hasta DATE, @FechaActual DATE, @ReferenciaActual NVARCHAR(100);
        SELECT @PlanId = periodo.PlanId, @Actual = periodo.VersionFila, @Hasta = periodo.Hasta,
               @FechaActual = periodo.FechaPago, @ReferenciaActual = periodo.ReferenciaPago
        FROM dbo.PlanPagoHYT AS periodo WITH (UPDLOCK, HOLDLOCK)
        WHERE periodo.Frecuencia = @Frecuencia AND periodo.Desde = @Desde;

        IF @PlanId IS NULL
            THROW 51000, N'Guarde la planificacion antes de confirmar el pago.', 1;
        DECLARE @Beneficio BIT = CASE WHEN @Frecuencia IN ('CTS','GRATIF') THEN 1 ELSE 0 END;
        IF @Beneficio=1 AND @FechaPago < CASE
            WHEN @Frecuencia='GRATIF' AND MONTH(@Desde)=7 THEN DATEFROMPARTS(YEAR(@Hasta),12,1)
            ELSE DATEADD(DAY,1,@Hasta) END
            THROW 51000, N'La fecha de pago debe corresponder al periodo del beneficio.', 1;

        DECLARE @Carpeta VARCHAR(24) = CASE @Frecuencia WHEN 'CTS' THEN 'PagoCTS'
            WHEN 'GRATIF' THEN 'PagoGratificacion' ELSE 'PagoPlanilla' END;

        IF EXISTS (
            SELECT 1
            FROM OPENJSON(@AdjuntosPago) WITH (
                NombreOriginal NVARCHAR(256), ClaveAlmacenamiento VARCHAR(200),
                TipoContenido VARCHAR(50), TamanoBytes BIGINT, SHA256 VARCHAR(65)
            ) AS adjunto
            CROSS APPLY (VALUES (CONCAT(@Carpeta, '/', @PlanId, '/'))) AS carpeta(Prefijo)
            CROSS APPLY (VALUES (SUBSTRING(adjunto.ClaveAlmacenamiento, LEN(carpeta.Prefijo) + 1, 200))) AS archivo(Nombre)
            WHERE NULLIF(TRIM(adjunto.NombreOriginal), N'') IS NULL OR LEN(adjunto.NombreOriginal) > 255
                OR adjunto.ClaveAlmacenamiento IS NULL
                OR LEFT(adjunto.ClaveAlmacenamiento, LEN(carpeta.Prefijo)) COLLATE Latin1_General_100_BIN2 <> carpeta.Prefijo
                OR LEN(archivo.Nombre) <> 36 OR SUBSTRING(archivo.Nombre, 33, 1) <> '.'
                OR LEFT(archivo.Nombre, 32) COLLATE Latin1_General_100_BIN2 LIKE '%[^a-f0-9]%'
                OR adjunto.TipoContenido IS NULL
                OR NOT ((RIGHT(archivo.Nombre, 4) = '.pdf' AND adjunto.TipoContenido = 'application/pdf')
                    OR (RIGHT(archivo.Nombre, 4) = '.png' AND adjunto.TipoContenido = 'image/png')
                    OR (RIGHT(archivo.Nombre, 4) = '.jpg' AND adjunto.TipoContenido = 'image/jpeg'))
                OR adjunto.TamanoBytes IS NULL OR adjunto.TamanoBytes NOT BETWEEN 1 AND 15728640
                OR adjunto.SHA256 IS NULL OR LEN(adjunto.SHA256) <> 64
                OR adjunto.SHA256 COLLATE Latin1_General_100_BIN2 LIKE '%[^A-F0-9]%'
        ) OR (SELECT SUM(adjunto.TamanoBytes)
              FROM OPENJSON(@AdjuntosPago) WITH (TamanoBytes BIGINT) AS adjunto) > 15728640
            THROW 51000, N'Los documentos del pago no son validos.', 1;

        IF @FechaActual IS NOT NULL
        BEGIN
            IF @FechaActual <> @FechaPago OR @ReferenciaActual <> @ReferenciaPago
                OR @ObservacionPago IS NOT NULL OR @AdjuntosPago IS NOT NULL
                THROW 51000, N'La planificacion ya esta pagada y cerrada.', 1;
            COMMIT TRANSACTION;
            SELECT @PlanId AS PlanId;
            RETURN;
        END;
        IF @Actual <> @VersionFila
            THROW 51000, N'La planificacion cambio. Vuelva a abrirla y revise los importes.', 1;

        IF EXISTS (
            SELECT 1 FROM dbo.TrabajadorHYT AS trabajador WITH (HOLDLOCK)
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
                AND NOT EXISTS (SELECT 1 FROM dbo.PlanPagoDetalleHYT AS detalle
                    WHERE detalle.PlanId = @PlanId AND detalle.TrabajadorId = trabajador.TrabajadorId))
            THROW 51000, N'Guarde la planificación para incorporar a los trabajadores pendientes antes de confirmar el pago.', 1;

        IF NOT EXISTS (SELECT 1 FROM dbo.PlanPagoDetalleHYT AS detalle
            WHERE detalle.PlanId = @PlanId AND detalle.Incluido = 1)
            THROW 51000, N'Incluya al menos un trabajador antes de confirmar el pago.', 1;

        IF @Beneficio=1 AND EXISTS (
            SELECT 1 FROM dbo.PlanPagoDetalleHYT AS detalle
            INNER JOIN dbo.TrabajadorHYT AS trabajador WITH (HOLDLOCK) ON trabajador.TrabajadorId=detalle.TrabajadorId
            WHERE detalle.PlanId=@PlanId AND detalle.Incluido=1 AND (detalle.Base<=0 OR NOT (trabajador.Tipo='PLANILLA' AND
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
                  AND (cese.FechaReingreso IS NULL OR cese.FechaReingreso>@Hasta)))))
            THROW 51000, N'Revise los importes positivos y el personal incluido antes de confirmar el beneficio.', 1;

        IF @Beneficio=0
        BEGIN
            IF EXISTS (
                SELECT 1 FROM dbo.PlanPagoDetalleHYT AS detalle
                INNER JOIN dbo.MovimientoPersonalHYT AS movimiento ON movimiento.TrabajadorId = detalle.TrabajadorId
                WHERE detalle.PlanId = @PlanId AND detalle.Incluido = 1 AND movimiento.MonedaCodigo = N'PEN'
                  AND movimiento.Concepto IN ('REMUNERACION', 'SERVICIO', 'DESCUENTO', 'PAGO')
                  AND movimiento.PeriodoDesde <= @Hasta AND movimiento.PeriodoHasta >= @Desde)
                THROW 51000, N'Hay movimientos de personal que ya cubren este periodo. Revise el estado de cuenta.', 1;

            DECLARE @TrabajadorId BIGINT, @Tipo VARCHAR(10), @Bruto DECIMAL(20,4),
                    @Descuento DECIMAL(20,4), @Neto DECIMAL(20,4), @Concepto VARCHAR(24),
                    @Operacion UNIQUEIDENTIFIER, @Descripcion NVARCHAR(300) = CONCAT(N'Planificacion de Planilla #', @PlanId);
            DECLARE trabajadores CURSOR LOCAL FAST_FORWARD FOR
                SELECT detalle.TrabajadorId, detalle.Tipo, detalle.Base + detalle.ImporteExtra, detalle.Descuento
                FROM dbo.PlanPagoDetalleHYT AS detalle
                WHERE detalle.PlanId = @PlanId AND detalle.Incluido = 1
                ORDER BY detalle.TrabajadorId;

            OPEN trabajadores;
            FETCH NEXT FROM trabajadores INTO @TrabajadorId, @Tipo, @Bruto, @Descuento;
            WHILE @@FETCH_STATUS = 0
            BEGIN
                SET @Concepto = CASE WHEN @Tipo = 'PLANILLA' THEN 'REMUNERACION' ELSE 'SERVICIO' END;
                SET @Neto = @Bruto - @Descuento;

                IF @Bruto > 0
                BEGIN
                    SET @Operacion = NEWID();
                    EXEC dbo.spu_MovimientoPersonalHYT_Registrar @UsuarioId, @Operacion, @TrabajadorId, @Concepto,
                         @FechaPago, @Descripcion, @Bruto, N'PEN', @Frecuencia, @Desde, @Hasta, @DevolverId = 0;
                END;
                IF @Descuento > 0
                BEGIN
                    SET @Operacion = NEWID();
                    EXEC dbo.spu_MovimientoPersonalHYT_Registrar @UsuarioId, @Operacion, @TrabajadorId, 'DESCUENTO',
                         @FechaPago, @Descripcion, @Descuento, N'PEN', @Frecuencia, @Desde, @Hasta, @DevolverId = 0;
                END;
                IF @Neto > 0
                BEGIN
                    SET @Operacion = NEWID();
                    EXEC dbo.spu_MovimientoPersonalHYT_Registrar @UsuarioId, @Operacion, @TrabajadorId, 'PAGO',
                         @FechaPago, @Descripcion, @Neto, N'PEN', @Frecuencia, @Desde, @Hasta, @ReferenciaPago, @DevolverId = 0;
                END;

                FETCH NEXT FROM trabajadores INTO @TrabajadorId, @Tipo, @Bruto, @Descuento;
            END;
            CLOSE trabajadores;
            DEALLOCATE trabajadores;
        END;

        UPDATE detalle SET Nombre=trabajador.NombreCompleto
        FROM dbo.PlanPagoDetalleHYT AS detalle
        INNER JOIN dbo.TrabajadorHYT AS trabajador ON trabajador.TrabajadorId=detalle.TrabajadorId
        WHERE detalle.PlanId=@PlanId AND trabajador.Nombres IS NOT NULL;

        IF @Beneficio=0
        BEGIN
            UPDATE detalle
            SET AbonoCapturado=1,
                BancoAbono=NULLIF(TRIM(trabajador.Banco),N''),
                CuentaAbonoUltimos4=CASE WHEN LEN(cuenta.Normalizada)>=4
                    AND RIGHT(cuenta.Normalizada,4) COLLATE Latin1_General_100_BIN2 NOT LIKE N'%[^0-9]%'
                    THEN RIGHT(cuenta.Normalizada,4) END
            FROM dbo.PlanPagoDetalleHYT AS detalle
            INNER JOIN dbo.TrabajadorHYT AS trabajador WITH (HOLDLOCK) ON trabajador.TrabajadorId=detalle.TrabajadorId
            CROSS APPLY (VALUES (CASE WHEN trabajador.CuentaInterbancaria IS NOT NULL
                AND TRIM(trabajador.Banco) COLLATE Latin1_General_100_CI_AI NOT IN
                    (N'BCP',N'Banco de Crédito',N'Banco de Crédito del Perú',N'Banco de Crédito del Perú (BCP)')
                THEN trabajador.CuentaInterbancaria ELSE trabajador.NumeroCuenta END)) AS destino(Cuenta)
            CROSS APPLY (VALUES (REPLACE(REPLACE(TRIM(destino.Cuenta), N' ', N''), N'-', N''))) AS cuenta(Normalizada)
            WHERE detalle.PlanId=@PlanId AND detalle.Incluido=1;
        END;

        IF @Frecuencia='CTS'
            UPDATE detalle SET CuentaCts=trabajador.CuentaCts, BancoCts=trabajador.BancoCts, CciCts=trabajador.CciCts
            FROM dbo.PlanPagoDetalleHYT AS detalle
            INNER JOIN dbo.TrabajadorHYT AS trabajador ON trabajador.TrabajadorId=detalle.TrabajadorId
            WHERE detalle.PlanId=@PlanId AND detalle.Incluido=1;

        UPDATE dbo.PlanPagoHYT
        SET FechaPago = @FechaPago, ReferenciaPago = @ReferenciaPago,
            ObservacionPago = @ObservacionPago, AdjuntosPago = @AdjuntosPago
        WHERE PlanId = @PlanId;
        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @PlanId);
        SET @Operacion = NEWID();
        DECLARE @Cambios NVARCHAR(MAX) = (SELECT @ReferenciaPago AS ReferenciaPago FOR JSON PATH, WITHOUT_ARRAY_WRAPPER);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @Operacion, N'PlanPagoHYT', @RegistroId,
             N'CONFIRMAR_PAGO', @EstadoNuevo = N'PAGADA', @FechaEvento = @FechaPago, @CambiosJson = @Cambios;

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
GRANT EXECUTE ON OBJECT::dbo.spu_PlanPagoHYT_ConfirmarPago TO hyt_app_executor;
GO
