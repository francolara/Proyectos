-- =============================================
-- Author:        FRANCO LARA
-- Create date:   09/11/2026
-- Description:   Implementa spu_ObligacionPersonalHYT_Guardar para obligaciones de Planillas.
-- =============================================
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   10/11/2026
-- Description:   Exige alta pendiente y conserva pagos anteriores al editar la programacion.
-- =============================================
-- Firma: FRANCO LARA | Create date: 24/11/2026 | Asigna un registro mensual, confirma con evidencia y protege pagos cerrados y el total calculado.
-- Firma: FRANCO LARA | Create date: 30/11/2026 | Exige aportes individuales conciliados antes de confirmar el pago.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_ObligacionPersonalHYT_Guardar
    @UsuarioId NVARCHAR(128),
    @Tipo VARCHAR(3),
    @Entidad NVARCHAR(120),
    @Mes DATE,
    @Importe DECIMAL(20,4),
    @Vencimiento DATE,
    @FechaPago DATE = NULL,
    @ReferenciaPago NVARCHAR(100) = NULL,
    @ObligacionId BIGINT = NULL,
    @VersionFila BINARY(8) = NULL,
    @ConservarPago BIT = 0,
    @ObservacionPago NVARCHAR(1000) = NULL,
    @AdjuntosPago NVARCHAR(MAX) = NULL,
    @DevolverId BIT = 1
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId, N'OBLIGACIONES.EDITAR') = 0
            THROW 51000, N'No tiene permiso para guardar obligaciones.', 1;

        IF @ConservarPago = 1
        BEGIN
            SET @FechaPago = NULL;
            SET @ReferenciaPago = NULL;
        END;
        SET @Entidad = NULLIF(TRIM(@Entidad), N'');
        SET @ReferenciaPago = NULLIF(TRIM(@ReferenciaPago), N'');
        DECLARE @Hoy DATE = CONVERT(DATE, DATEADD(HOUR, -5, SYSUTCDATETIME()));
        IF @Tipo IS NULL OR @Tipo NOT IN ('AFP', 'ONP') OR @Entidad IS NULL OR @Mes IS NULL
           OR DAY(@Mes) <> 1 OR @Importe IS NULL OR @Importe <= 0 OR @Importe <> ROUND(@Importe, 2)
           OR @Vencimiento IS NULL
           OR (@ObligacionId IS NULL AND @FechaPago IS NOT NULL)
           OR (@FechaPago IS NULL AND @ReferenciaPago IS NOT NULL)
           OR (@FechaPago IS NOT NULL AND (@ReferenciaPago IS NULL OR @FechaPago > @Hoy))
            THROW 51000, N'Revise la entidad, el mes, el importe y las fechas de la obligacion.', 1;

        SET @ObservacionPago = NULLIF(TRIM(@ObservacionPago), N'');
        IF (@FechaPago IS NULL AND (@ObservacionPago IS NOT NULL OR @AdjuntosPago IS NOT NULL))
            OR (@AdjuntosPago IS NOT NULL AND ISJSON(@AdjuntosPago, ARRAY) <> 1)
            THROW 51000, N'Los documentos del pago no son validos.', 1;

        IF EXISTS (
            SELECT 1
            FROM OPENJSON(@AdjuntosPago) WITH (
                NombreOriginal NVARCHAR(256), ClaveAlmacenamiento VARCHAR(200),
                TipoContenido VARCHAR(50), TamanoBytes BIGINT, SHA256 VARCHAR(65)
            ) AS adjunto
            CROSS APPLY (VALUES (CONCAT('PagoPensiones/', @ObligacionId, '/'))) AS carpeta(Prefijo)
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

        BEGIN TRANSACTION;
        IF NOT EXISTS (SELECT 1 FROM dbo.PlanPensionHYT AS periodo WITH (UPDLOCK,HOLDLOCK) WHERE periodo.Mes=@Mes)
            INSERT INTO dbo.PlanPensionHYT (Mes) VALUES (@Mes);
        DECLARE @Accion NVARCHAR(60) = N'MODIFICAR';
        IF @ObligacionId IS NULL
        BEGIN
            INSERT INTO dbo.ObligacionPersonalHYT (Tipo, Entidad, Mes, Importe, Vencimiento, FechaPago, ReferenciaPago)
            VALUES (@Tipo, @Entidad, @Mes, @Importe, @Vencimiento, @FechaPago, @ReferenciaPago);
            SET @ObligacionId = SCOPE_IDENTITY();
            SET @Accion = N'REGISTRAR';
        END
        ELSE
        BEGIN
            IF EXISTS (SELECT 1 FROM dbo.ObligacionPersonalHYT AS obligacion WITH (UPDLOCK, HOLDLOCK)
                WHERE obligacion.ObligacionId=@ObligacionId AND obligacion.VersionFila=@VersionFila AND obligacion.FechaPago IS NOT NULL)
                THROW 51000, N'La pension ya esta pagada y cerrada.', 1;
            IF @DevolverId=1 AND EXISTS (
                SELECT 1 FROM dbo.ObligacionPersonalHYT AS obligacion
                WHERE obligacion.ObligacionId=@ObligacionId AND obligacion.VersionFila=@VersionFila
                    AND obligacion.Aportes IS NOT NULL AND (@FechaPago IS NULL OR @Importe<>obligacion.Importe))
                THROW 51000,N'El importe se calcula desde los aportes de la planificacion.',1;
            IF @FechaPago IS NOT NULL
            BEGIN
                IF EXISTS (
                    SELECT 1
                    FROM dbo.ObligacionPersonalHYT AS obligacion WITH (UPDLOCK, HOLDLOCK)
                    OUTER APPLY (
                        SELECT SUM(aporte.Estimado) AS Total
                        FROM OPENJSON(obligacion.Aportes) WITH (Estimado DECIMAL(20,4)) AS aporte
                    ) AS detalle
                    WHERE obligacion.ObligacionId = @ObligacionId AND obligacion.VersionFila = @VersionFila
                        AND (detalle.Total IS NULL OR detalle.Total <> @Importe OR obligacion.Importe <> @Importe
                            OR obligacion.Tipo <> @Tipo OR obligacion.Entidad <> @Entidad OR obligacion.Mes <> @Mes))
                    THROW 51000, N'Guarde los aportes individuales y verifique que coincidan con el total antes de confirmar.', 1;
                SET @Accion = N'CONFIRMAR_PAGO';
            END;

            UPDATE dbo.ObligacionPersonalHYT
            SET Tipo = @Tipo, Entidad = @Entidad, Mes = @Mes, Importe = @Importe, Vencimiento = @Vencimiento,
                FechaPago = @FechaPago, ReferenciaPago = @ReferenciaPago,
                ObservacionPago = @ObservacionPago, AdjuntosPago = @AdjuntosPago
            WHERE ObligacionId = @ObligacionId AND VersionFila = @VersionFila;
            IF @@ROWCOUNT = 0
                THROW 51000, N'La obligacion cambio o no existe. Vuelva a abrirla.', 1;
        END;

        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @ObligacionId);
        DECLARE @CorrelacionId UNIQUEIDENTIFIER = NEWID();
        DECLARE @Cambios NVARCHAR(MAX) = (
            SELECT @Tipo AS Tipo, @Entidad AS Entidad, @Mes AS Mes, @Importe AS Importe,
                   @Vencimiento AS Vencimiento, @FechaPago AS FechaPago, @ReferenciaPago AS ReferenciaPago
            FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES
        );
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'ObligacionPersonalHYT',
             @RegistroId, @Accion, @CambiosJson = @Cambios;
        COMMIT TRANSACTION;
        IF @DevolverId=1 SELECT @ObligacionId AS ObligacionId;
    END TRY
    BEGIN CATCH
        IF XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
GO
