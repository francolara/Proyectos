-- Firma: FRANCO LARA | Create date: 09/12/2026 | Guarda y valida el sueldo total mensual de planilla y conserva el valor en llamadas anteriores.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   09/11/2026
-- Description:   Guarda trabajadores con cargo, sueldo base, horario, regimen y frecuencia. Incluye el CCI con permiso bancario.
-- =============================================
-- Firma: FRANCO LARA | Create date: 10/11/2026 | Guarda los conceptos habituales y datos de Telecrédito con los permisos existentes.
-- Firma: FRANCO LARA | Create date: 11/11/2026 | Guarda nombres y apellidos y compone el nombre completo en orden Apellidos Nombres.
-- Firma: FRANCO LARA | Create date: 24/11/2026 | Valida y guarda banco, cuenta y CCI CTS de forma independiente con permiso bancario.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_TrabajadorHYT_Guardar
    @UsuarioId NVARCHAR(128),
    @Documento NVARCHAR(20),
    @NombreCompleto NVARCHAR(180),
    @Tipo VARCHAR(10),
    @FechaIngreso DATE,
    @Activo BIT,
    @TrabajadorId BIGINT = NULL,
    @VersionFila BINARY(8) = NULL,
    @ActualizarCuenta BIT = 0,
    @Banco NVARCHAR(80) = NULL,
    @NumeroCuenta NVARCHAR(34) = NULL,
    @CargoId BIGINT = NULL,
    @SueldoMensual DECIMAL(20,4) = NULL,
    @ActualizarPuesto BIT = 0,
    @HoraEntradaHabitual TIME(0) = NULL,
    @HoraSalidaHabitual TIME(0) = NULL,
    @RegimenPrevisional VARCHAR(3) = NULL,
    @AdministradoraAFP NVARCHAR(100) = NULL,
    @FrecuenciaPago VARCHAR(10) = NULL,
    @ActualizarPlanificacion BIT = 0,
    @CuentaInterbancaria VARCHAR(100) = NULL,
    @ActualizarCCI BIT = 0,
    @Conceptos NVARCHAR(MAX) = NULL,
    @ActualizarIdentidadBcp BIT=0, @TipoDocumentoBcp CHAR(1)=NULL, @DocumentoBcp VARCHAR(40)=NULL,
    @ActualizarAbonoBcp BIT=0, @TipoCuentaBcp CHAR(1)=NULL, @MonedaCuentaBcp CHAR(3)=NULL,
    @Nombres NVARCHAR(180)=NULL, @Apellidos NVARCHAR(180)=NULL
    , @ActualizarCuentaCts BIT=0, @CuentaCts VARCHAR(100)=NULL, @BancoCts NVARCHAR(80)=NULL, @CciCts VARCHAR(100)=NULL,
      @SueldoTotalMensual DECIMAL(20,4)=NULL, @ActualizarSueldoTotal BIT=0
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId, N'TRABAJADORES.EDITAR') = 0
            THROW 51000, N'No tiene permiso para guardar trabajadores.', 1;

        SET @Nombres=NULLIF(TRIM(@Nombres),N'');
        SET @Apellidos=NULLIF(TRIM(@Apellidos),N'');
        IF @Nombres IS NOT NULL OR @Apellidos IS NOT NULL
        BEGIN
            IF @Nombres IS NULL OR @Apellidos IS NULL OR LEN(@Apellidos)+1+LEN(@Nombres)>180
                THROW 51000,N'Indica nombres y apellidos. El nombre completo admite hasta 180 caracteres.',1;
            SET @NombreCompleto=CONCAT(@Apellidos,N' ',@Nombres);
        END;
        SET @NombreCompleto = NULLIF(TRIM(@NombreCompleto), N'');
        SET @Documento = NULLIF(TRIM(@Documento), N'');
        IF @Documento IS NULL OR @Tipo IS NULL OR @Tipo NOT IN ('PLANILLA', 'EXTERNO')
           OR @FechaIngreso IS NULL
           OR @NombreCompleto IS NULL OR @Activo IS NULL
            THROW 51000, N'Indique documento, nombre, tipo y fecha de ingreso.', 1;

        SET @Banco = NULLIF(TRIM(@Banco), N'');
        SET @NumeroCuenta = NULLIF(TRIM(@NumeroCuenta), N'');
        SET @CuentaInterbancaria = NULLIF(TRIM(@CuentaInterbancaria), '');
        IF @ActualizarAbonoBcp=1 AND (@ActualizarCuenta<>1
            OR (@TipoCuentaBcp IS NOT NULL AND @TipoCuentaBcp NOT IN ('A','C','M','B'))
            OR (@MonedaCuentaBcp IS NOT NULL AND @MonedaCuentaBcp NOT IN ('PEN','USD')))
            THROW 51000,N'Revisa el tipo y la moneda de la cuenta de abono.',1;
        IF @ActualizarIdentidadBcp=1
        BEGIN
            SET @DocumentoBcp=NULLIF(TRIM(@DocumentoBcp),'');
            DECLARE @IdentidadBcp NVARCHAR(40)=COALESCE(@DocumentoBcp,@Documento);
            IF (@TipoDocumentoBcp IS NULL AND @DocumentoBcp IS NOT NULL)
                OR (@TipoDocumentoBcp IS NOT NULL AND (@TipoDocumentoBcp NOT IN ('1','3','4')
                    OR LEN(@IdentidadBcp) NOT BETWEEN 1 AND 12
                    OR @IdentidadBcp COLLATE Latin1_General_100_BIN2 LIKE '%[^0-9A-Za-z]%'
                    OR (@TipoDocumentoBcp='1' AND (LEN(@IdentidadBcp)<>8
                        OR @IdentidadBcp COLLATE Latin1_General_100_BIN2 LIKE '%[^0-9]%'))))
                THROW 51000,N'Revisa el tipo y número del documento de identidad para Telecrédito.',1;
        END;
        IF @ActualizarCCI = 1 AND @ActualizarCuenta <> 1
            THROW 51000, N'El CCI requiere autorizacion para actualizar la cuenta bancaria.', 1;

        IF @ActualizarCuenta = 1
        BEGIN
            IF dbo.fn_HYTPermiso(@UsuarioId, N'TRABAJADORES.CUENTA') = 0
                THROW 51000, N'No tiene permiso para cambiar datos bancarios.', 1;

            IF (@Banco IS NULL AND (@NumeroCuenta IS NOT NULL OR @CuentaInterbancaria IS NOT NULL))
               OR (@Banco IS NOT NULL AND @NumeroCuenta IS NULL AND @CuentaInterbancaria IS NULL
                   AND (@ActualizarCCI=1 OR @TrabajadorId IS NULL))
                THROW 51000, N'Indica el banco y el número de cuenta o CCI.', 1;

            IF @ActualizarCCI = 1 AND @CuentaInterbancaria IS NOT NULL
                AND (@Banco IS NULL OR DATALENGTH(@CuentaInterbancaria) <> 20
                     OR @CuentaInterbancaria COLLATE Latin1_General_100_BIN2 LIKE '%[^0-9]%')
                THROW 51000, N'Indique un banco y un CCI de veinte digitos.', 1;
        END;

        SET @AdministradoraAFP = NULLIF(TRIM(@AdministradoraAFP), N'');
        IF @ActualizarPlanificacion = 1 AND (
            (@HoraEntradaHabitual IS NULL AND @HoraSalidaHabitual IS NOT NULL)
            OR (@HoraEntradaHabitual IS NOT NULL AND @HoraSalidaHabitual IS NULL)
            OR @HoraEntradaHabitual = @HoraSalidaHabitual
            OR (@RegimenPrevisional IS NOT NULL AND @RegimenPrevisional NOT IN ('AFP', 'ONP'))
            OR (@AdministradoraAFP IS NOT NULL AND COALESCE(@RegimenPrevisional, '') <> 'AFP')
            OR (@FrecuenciaPago IS NOT NULL AND @FrecuenciaPago NOT IN ('SEMANAL', 'QUINCENAL', 'MENSUAL')))
            THROW 51000, N'Revise el horario, regimen previsional y frecuencia de pago.', 1;

        IF @ActualizarCuentaCts=1
        BEGIN
            IF dbo.fn_HYTPermiso(@UsuarioId,N'TRABAJADORES.CUENTA')=0
                THROW 51000,N'No tiene permiso para modificar la cuenta CTS.',1;
            SET @CuentaCts=NULLIF(TRIM(@CuentaCts),'');
            SET @BancoCts=NULLIF(TRIM(@BancoCts),N'');
            SET @CciCts=NULLIF(TRIM(@CciCts),'');
            IF @BancoCts IS NULL AND @CuentaCts IS NOT NULL AND @CciCts IS NULL SET @BancoCts=N'BCP';
            IF (@BancoCts IS NULL AND @CciCts IS NOT NULL)
                OR (@BancoCts IS NOT NULL AND @CuentaCts IS NULL AND @CciCts IS NULL)
                OR LEN(@CuentaCts)>34
                OR (@CciCts IS NOT NULL AND (LEN(@CciCts)<>20 OR @CciCts COLLATE Latin1_General_100_BIN2 LIKE '%[^0-9]%'))
                THROW 51000,N'Revise el banco, la cuenta y el CCI CTS.',1;
            IF @BancoCts COLLATE Latin1_General_100_CI_AI IN
                (N'BCP',N'Banco de Crédito',N'Banco de Crédito del Perú',N'Banco de Crédito del Perú (BCP)')
                AND @CuentaCts IS NOT NULL AND (LEN(@CuentaCts)<>14
                    OR @CuentaCts COLLATE Latin1_General_100_BIN2 LIKE '%[^0-9]%'
                    OR SUBSTRING(@CuentaCts,12,1)<>'0' OR @CuentaCts='00000000000000')
                THROW 51000,N'Revise la cuenta CTS BCP en soles.',1;
        END;

        IF @ActualizarSueldoTotal = 1 AND @Tipo = 'PLANILLA' AND @SueldoTotalMensual IS NOT NULL
            AND (@SueldoTotalMensual <= 0 OR @SueldoTotalMensual <> ROUND(@SueldoTotalMensual, 2))
            THROW 51000, N'Indica un sueldo total mensual positivo con hasta dos decimales.', 1;

        BEGIN TRANSACTION;
        IF @ActualizarPuesto = 1
        BEGIN
            IF @SueldoMensual IS NOT NULL AND (@SueldoMensual <= 0 OR @SueldoMensual <> ROUND(@SueldoMensual, 2))
                THROW 51000, N'Indique un sueldo positivo con hasta dos decimales.', 1;
            IF @CargoId IS NOT NULL AND NOT EXISTS (
                SELECT 1 FROM dbo.CargoTrabajadorHYT AS cargo WITH (HOLDLOCK)
                WHERE cargo.CargoId = @CargoId AND (cargo.Activo = 1 OR EXISTS (
                    SELECT 1 FROM dbo.TrabajadorHYT AS trabajador
                    WHERE trabajador.TrabajadorId = @TrabajadorId AND trabajador.CargoId = @CargoId)))
                THROW 51000, N'Seleccione un cargo activo.', 1;
        END;

        DECLARE @Accion NVARCHAR(60) = N'MODIFICAR';
        IF @TrabajadorId IS NULL
        BEGIN
            INSERT INTO dbo.TrabajadorHYT (Documento, NombreCompleto, Nombres, Apellidos, Tipo, FechaIngreso, Banco, NumeroCuenta, CuentaInterbancaria, Activo, CargoId, SueldoMensual,
                 HoraEntradaHabitual, HoraSalidaHabitual, RegimenPrevisional, AdministradoraAFP, FrecuenciaPago,
                 TipoDocumentoBcp, DocumentoBcp, TipoCuentaBcp, MonedaCuentaBcp, CuentaCts, BancoCts, CciCts, SueldoTotalMensual)
            VALUES (@Documento, @NombreCompleto, @Nombres, @Apellidos, @Tipo, @FechaIngreso, CASE WHEN @ActualizarCuenta = 1 THEN @Banco END,
                    CASE WHEN @ActualizarCuenta = 1 THEN @NumeroCuenta END,
                    CASE WHEN @ActualizarCuenta = 1 AND @ActualizarCCI = 1 THEN @CuentaInterbancaria END, @Activo,
                    CASE WHEN @ActualizarPuesto = 1 THEN @CargoId END, CASE WHEN @ActualizarPuesto = 1 THEN @SueldoMensual END,
                    CASE WHEN @ActualizarPlanificacion = 1 THEN @HoraEntradaHabitual END,
                    CASE WHEN @ActualizarPlanificacion = 1 THEN @HoraSalidaHabitual END,
                    CASE WHEN @ActualizarPlanificacion = 1 THEN @RegimenPrevisional END,
                    CASE WHEN @ActualizarPlanificacion = 1 THEN @AdministradoraAFP END,
                    CASE WHEN @ActualizarPlanificacion = 1 THEN @FrecuenciaPago END,
                    CASE WHEN @ActualizarIdentidadBcp=1 THEN @TipoDocumentoBcp END,
                    CASE WHEN @ActualizarIdentidadBcp=1 THEN @DocumentoBcp END,
                    CASE WHEN @ActualizarAbonoBcp=1 THEN @TipoCuentaBcp END,
                    CASE WHEN @ActualizarAbonoBcp=1 THEN @MonedaCuentaBcp END,
                    CASE WHEN @ActualizarCuentaCts=1 THEN @CuentaCts END,
                    CASE WHEN @ActualizarCuentaCts=1 THEN @BancoCts END,
                    CASE WHEN @ActualizarCuentaCts=1 THEN @CciCts END,
                    CASE WHEN @Tipo='PLANILLA' AND @ActualizarSueldoTotal=1 THEN @SueldoTotalMensual END);
            SET @TrabajadorId = SCOPE_IDENTITY();
            SET @Accion = N'CREAR';
        END
        ELSE
        BEGIN
            UPDATE dbo.TrabajadorHYT
            SET Documento = @Documento,
                NombreCompleto = CASE WHEN @Nombres IS NOT NULL OR Nombres IS NULL THEN @NombreCompleto ELSE NombreCompleto END,
                Nombres=COALESCE(@Nombres,Nombres), Apellidos=COALESCE(@Apellidos,Apellidos), Activo = @Activo,
                Tipo = @Tipo, FechaIngreso = @FechaIngreso,
                CargoId = CASE WHEN @ActualizarPuesto = 1 THEN @CargoId ELSE CargoId END,
                SueldoMensual = CASE WHEN @ActualizarPuesto = 1 THEN @SueldoMensual ELSE SueldoMensual END,
                SueldoTotalMensual = CASE WHEN @Tipo<>'PLANILLA' THEN NULL
                    WHEN @ActualizarSueldoTotal=1 THEN @SueldoTotalMensual ELSE SueldoTotalMensual END,
                HoraEntradaHabitual = CASE WHEN @ActualizarPlanificacion = 1 THEN @HoraEntradaHabitual ELSE HoraEntradaHabitual END,
                HoraSalidaHabitual = CASE WHEN @ActualizarPlanificacion = 1 THEN @HoraSalidaHabitual ELSE HoraSalidaHabitual END,
                RegimenPrevisional = CASE WHEN @ActualizarPlanificacion = 1 THEN @RegimenPrevisional ELSE RegimenPrevisional END,
                AdministradoraAFP = CASE WHEN @ActualizarPlanificacion = 1 THEN @AdministradoraAFP ELSE AdministradoraAFP END,
                FrecuenciaPago = CASE WHEN @ActualizarPlanificacion = 1 THEN @FrecuenciaPago ELSE FrecuenciaPago END,
                Banco = CASE WHEN @ActualizarCuenta = 1 THEN @Banco ELSE Banco END,
                CuentaInterbancaria = CASE WHEN @ActualizarCuenta = 1 AND @Banco IS NULL THEN NULL
                    WHEN @ActualizarCuenta = 1 AND @ActualizarCCI = 1 THEN @CuentaInterbancaria ELSE CuentaInterbancaria END,
                NumeroCuenta = CASE WHEN @ActualizarCuenta = 1 THEN @NumeroCuenta ELSE NumeroCuenta END,
                TipoDocumentoBcp=CASE WHEN @ActualizarIdentidadBcp=1 THEN @TipoDocumentoBcp ELSE TipoDocumentoBcp END,
                DocumentoBcp=CASE WHEN @ActualizarIdentidadBcp=1 THEN @DocumentoBcp ELSE DocumentoBcp END,
                TipoCuentaBcp=CASE WHEN @ActualizarAbonoBcp=1 THEN @TipoCuentaBcp ELSE TipoCuentaBcp END,
                MonedaCuentaBcp=CASE WHEN @ActualizarAbonoBcp=1 THEN @MonedaCuentaBcp ELSE MonedaCuentaBcp END,
                CuentaCts=CASE WHEN @ActualizarCuentaCts=1 THEN @CuentaCts ELSE CuentaCts END,
                BancoCts=CASE WHEN @ActualizarCuentaCts=1 THEN @BancoCts ELSE BancoCts END,
                CciCts=CASE WHEN @ActualizarCuentaCts=1 THEN @CciCts ELSE CciCts END
            WHERE TrabajadorId = @TrabajadorId AND VersionFila = @VersionFila;

            IF @@ROWCOUNT = 0
                THROW 51000, N'El trabajador cambio o ya no existe. Vuelva a abrir su ficha.', 1;
        END;

        IF @Conceptos IS NOT NULL
        BEGIN
            IF ISJSON(@Conceptos,ARRAY)<>1 OR (SELECT COUNT(1) FROM OPENJSON(@Conceptos))>200
                THROW 51000,N'Revisa los conceptos seleccionados.',1;
            IF EXISTS (
                SELECT 1 FROM OPENJSON(@Conceptos) AS entrada
                LEFT JOIN dbo.ConceptoPlanillaHYT AS concepto WITH (HOLDLOCK)
                    ON concepto.ConceptoId=TRY_CONVERT(BIGINT,entrada.value)
                LEFT JOIN dbo.TrabajadorConceptoHYT AS asignado
                    ON asignado.TrabajadorId=@TrabajadorId AND asignado.ConceptoId=concepto.ConceptoId
                WHERE entrada.type<>2 OR concepto.ConceptoId IS NULL OR concepto.Regimen IS NOT NULL
                    OR (concepto.Activo=0 AND asignado.ConceptoId IS NULL))
                THROW 51000,N'Uno de los conceptos seleccionados ya no está disponible.',1;
            DELETE FROM dbo.TrabajadorConceptoHYT WHERE TrabajadorId=@TrabajadorId;
            INSERT INTO dbo.TrabajadorConceptoHYT(TrabajadorId,ConceptoId)
            SELECT @TrabajadorId,CONVERT(BIGINT,entrada.value)
            FROM OPENJSON(@Conceptos) AS entrada GROUP BY CONVERT(BIGINT,entrada.value);
        END;

        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @TrabajadorId);
        DECLARE @CorrelacionId UNIQUEIDENTIFIER = NEWID();
        DECLARE @Cambios NVARCHAR(MAX) = (
            SELECT @Documento AS Documento, trabajador.NombreCompleto AS NombreCompleto, @Activo AS Activo,
                   trabajador.Nombres, trabajador.Apellidos,
                   @Tipo AS Tipo, @FechaIngreso AS FechaIngreso, @ActualizarCuenta AS ActualizoCuenta, @ActualizarCCI AS ActualizoCCI,
                   @ActualizarPuesto AS ActualizoPuesto, @CargoId AS CargoId, @ActualizarPlanificacion AS ActualizoPlanificacion,
                   @HoraEntradaHabitual AS HoraEntradaHabitual, @HoraSalidaHabitual AS HoraSalidaHabitual,
                   @RegimenPrevisional AS RegimenPrevisional, @AdministradoraAFP AS AdministradoraAFP, @FrecuenciaPago AS FrecuenciaPago,
                   @ActualizarIdentidadBcp AS ActualizoIdentidadBcp,@ActualizarAbonoBcp AS ActualizoAbonoBcp,
                   @ActualizarSueldoTotal AS ActualizoSueldoTotal,
                   JSON_QUERY(@Conceptos) AS Conceptos
            FROM dbo.TrabajadorHYT AS trabajador WHERE trabajador.TrabajadorId=@TrabajadorId
            FOR JSON PATH, WITHOUT_ARRAY_WRAPPER
        );
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'TrabajadorHYT',
             @RegistroId, @Accion, @CambiosJson = @Cambios;
        COMMIT TRANSACTION;

        SELECT @TrabajadorId AS TrabajadorId;
    END TRY
    BEGIN CATCH
        IF XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
GO
