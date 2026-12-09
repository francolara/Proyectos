-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Crea o edita un cliente con validación de documento SUNAT, concurrencia y auditoría.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_MantCliente_Guardar
    @UsuarioId NVARCHAR(128), @CorrelacionId UNIQUEIDENTIFIER, @Datos NVARCHAR(MAX),
    @Id BIGINT = NULL, @VersionOriginal BINARY(8) = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT = 0;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, CASE WHEN @Id IS NULL THEN N'CLIENTES.CREAR' ELSE N'CLIENTES.MODIFICAR' END) = 0
            THROW 51700, N'[ADM_PERMISO] No tiene permiso para esta acción.', 1;
        IF @@TRANCOUNT <> 0 THROW 51202, N'[ADM_VALIDACION] La operación administra su transacción.', 1;
        IF ISJSON(@Datos) <> 1 THROW 51203, N'[ADM_VALIDACION] Datos no válidos.', 1;
        IF EXISTS (SELECT 1 FROM OPENJSON(@Datos) AS campo INNER JOIN (VALUES (N'TipoEntidad', 20), (N'TipoIdentificacion', 1), (N'NumeroIdentificacion', 15),
                (N'RazonSocial', 200), (N'Nombres', 150), (N'Apellidos', 150), (N'NombreComercial', 200), (N'DireccionFiscal', 300),
                (N'CodigoUbigeo', 6), (N'CorreoComprobantes', 256), (N'Telefono', 50), (N'CondicionPago', 10)) AS limite(Nombre, Largo)
            ON limite.Nombre = campo.[key] COLLATE DATABASE_DEFAULT WHERE LEN(campo.value) > limite.Largo)
            THROW 51204, N'[ADM_VALIDACION] Un campo supera su longitud permitida.', 1;
        DECLARE @TipoEntidad NVARCHAR(20) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.TipoEntidad'))), N''),
            @TipoIdentificacion NVARCHAR(1) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.TipoIdentificacion'))), N''),
            @NumeroIdentificacion NVARCHAR(15) = UPPER(NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.NumeroIdentificacion'))), N'')),
            @RazonSocial NVARCHAR(200) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.RazonSocial'))), N''),
            @Nombres NVARCHAR(150) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Nombres'))), N''),
            @Apellidos NVARCHAR(150) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Apellidos'))), N''),
            @NombreComercial NVARCHAR(200) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.NombreComercial'))), N''),
            @DireccionFiscal NVARCHAR(300) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.DireccionFiscal'))), N''),
            @CodigoUbigeo CHAR(6) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.CodigoUbigeo'))), N''),
            @CorreoComprobantes NVARCHAR(256) = LOWER(NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.CorreoComprobantes'))), N'')),
            @Telefono NVARCHAR(50) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Telefono'))), N''),
            @CondicionPago NVARCHAR(10) = COALESCE(NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.CondicionPago'))), N''), N'CONTADO'),
            @DiasCredito SMALLINT = TRY_CONVERT(SMALLINT, JSON_VALUE(@Datos, N'$.DiasCredito')),
            @AgenteRetencion BIT = COALESCE(TRY_CONVERT(BIT, JSON_VALUE(@Datos, N'$.AgenteRetencion')), 0),
            @Activo BIT = TRY_CONVERT(BIT, JSON_VALUE(@Datos, N'$.Activo'));
        IF @TipoEntidad IS NULL OR @TipoEntidad NOT IN (N'JURIDICA', N'NATURAL') THROW 51213, N'[ADM_VALIDACION] Selecciona el tipo de cliente.', 1;
        IF @Activo IS NULL THROW 51205, N'[ADM_VALIDACION] Indica si el cliente está activo.', 1;
        IF @TipoEntidad = N'JURIDICA' SET @TipoIdentificacion = N'6';
        IF @TipoIdentificacion IS NULL OR NOT EXISTS (SELECT 1 FROM dbo.CatSunatTipoDocIdentidad AS tipo WHERE tipo.Codigo = @TipoIdentificacion AND tipo.Activo = 1)
            THROW 51205, N'[ADM_VALIDACION] Selecciona el tipo de documento.', 1;
        IF @TipoIdentificacion <> N'0' AND @NumeroIdentificacion IS NULL THROW 51205, N'[ADM_VALIDACION] Ingresa el número de documento.', 1;
        IF @TipoIdentificacion = N'6' AND (LEN(@NumeroIdentificacion) <> 11 OR @NumeroIdentificacion LIKE N'%[^0-9]%' OR LEFT(@NumeroIdentificacion, 2) NOT IN (N'10', N'15', N'16', N'17', N'20'))
            THROW 51204, N'[ADM_VALIDACION] El RUC debe tener 11 dígitos y empezar con 10, 15, 16, 17 o 20.', 1;
        IF @TipoIdentificacion = N'1' AND (LEN(@NumeroIdentificacion) <> 8 OR @NumeroIdentificacion LIKE N'%[^0-9]%')
            THROW 51204, N'[ADM_VALIDACION] El DNI debe tener 8 dígitos.', 1;
        IF @TipoIdentificacion IN (N'4', N'7', N'A', N'B') AND (LEN(@NumeroIdentificacion) > 15 OR @NumeroIdentificacion COLLATE Latin1_General_100_BIN2 LIKE N'%[^A-Z0-9]%')
            THROW 51204, N'[ADM_VALIDACION] El documento admite hasta 15 letras o números.', 1;
        IF @TipoEntidad = N'JURIDICA' AND @RazonSocial IS NULL THROW 51214, N'[ADM_VALIDACION] Completa la razón social.', 1;
        IF @TipoEntidad = N'NATURAL' AND (@Nombres IS NULL OR @Apellidos IS NULL) THROW 51214, N'[ADM_VALIDACION] Completa nombres y apellidos.', 1;
        IF @TipoEntidad = N'JURIDICA' BEGIN SET @Nombres = NULL; SET @Apellidos = NULL; END
        ELSE SET @RazonSocial = NULL;
        IF @CodigoUbigeo IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.UbigeoDistritos AS distrito WHERE distrito.CodigoUbigeo = @CodigoUbigeo AND distrito.Activo = 1)
            THROW 51228, N'[ADM_VALIDACION] Selecciona un ubigeo válido.', 1;
        IF @CorreoComprobantes IS NOT NULL AND @CorreoComprobantes NOT LIKE N'%_@_%._%' THROW 51204, N'[ADM_VALIDACION] Ingresa un correo válido para comprobantes.', 1;
        IF @CondicionPago NOT IN (N'CONTADO', N'CREDITO') THROW 51204, N'[ADM_VALIDACION] Selecciona la condición de pago.', 1;
        IF @CondicionPago = N'CONTADO' SET @DiasCredito = NULL;
        IF @CondicionPago = N'CREDITO' AND (@DiasCredito IS NULL OR @DiasCredito NOT BETWEEN 1 AND 365)
            THROW 51204, N'[ADM_VALIDACION] Indica los días de crédito (1 a 365).', 1;
        BEGIN TRANSACTION;
        SET @Propia = 1;
        DECLARE @Anterior NVARCHAR(MAX), @Posterior NVARCHAR(MAX), @Codigo NVARCHAR(40);
        IF @Id IS NOT NULL
        BEGIN
            SELECT @Anterior = (SELECT anterior.Codigo, anterior.TipoEntidad, anterior.TipoIdentificacion, anterior.NumeroIdentificacion, anterior.RazonSocial,
                    anterior.Nombres, anterior.Apellidos, anterior.NombreComercial, anterior.DireccionFiscal, anterior.CodigoUbigeo, anterior.CorreoComprobantes,
                    anterior.Telefono, anterior.CondicionPago, anterior.DiasCredito, anterior.AgenteRetencion, anterior.Activo
                    FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES)
            FROM dbo.Cliente AS anterior WITH (UPDLOCK, HOLDLOCK)
            WHERE anterior.ClienteId = @Id AND anterior.VersionFila = @VersionOriginal;
            IF @Anterior IS NULL THROW 51209, N'[ADM_CONCURRENCIA] El registro cambió o ya no existe. Vuelve a consultarlo.', 1;
            IF @Activo <> TRY_CONVERT(BIT, JSON_VALUE(@Anterior, N'$.Activo')) AND dbo.fn_AdmPermiso(@UsuarioId, N'CLIENTES.ACTIVAR') = 0
                THROW 51700, N'[ADM_PERMISO] No tiene permiso para activar o desactivar clientes.', 1;
            SET @Codigo = JSON_VALUE(@Anterior, N'$.Codigo');
        END
        ELSE
        BEGIN
            DECLARE @Bloqueo INT, @Siguiente BIGINT, @Texto NVARCHAR(20);
            EXEC @Bloqueo = sys.sp_getapplock @Resource = N'ADM:Codigo:Cliente', @LockMode = N'Exclusive', @LockOwner = N'Transaction', @LockTimeout = 10000;
            IF @Bloqueo < 0 THROW 51224, N'[ADM_VALIDACION] No se pudo asignar el código interno. Inténtalo nuevamente.', 1;
            WHILE 1 = 1
            BEGIN
                SET @Siguiente = NEXT VALUE FOR dbo.SecuenciaCodigoCliente;
                SET @Texto = CONVERT(NVARCHAR(20), @Siguiente);
                SET @Codigo = N'CLI-' + CASE WHEN LEN(@Texto) < 5 THEN REPLICATE(N'0', 5 - LEN(@Texto)) ELSE N'' END + @Texto;
                IF NOT EXISTS (SELECT 1 FROM dbo.Cliente AS existente WITH (UPDLOCK, HOLDLOCK) WHERE existente.Codigo = @Codigo) BREAK;
            END;
        END;
        IF @NumeroIdentificacion IS NOT NULL AND EXISTS (SELECT 1 FROM dbo.Cliente AS otro WHERE otro.TipoIdentificacion = @TipoIdentificacion
                AND otro.NumeroIdentificacion = @NumeroIdentificacion AND (@Id IS NULL OR otro.ClienteId <> @Id))
            THROW 51210, N'[ADM_VALIDACION] Ya existe un cliente con ese documento.', 1;
        IF @Id IS NULL
        BEGIN
            INSERT INTO dbo.Cliente (Codigo, TipoEntidad, TipoIdentificacion, NumeroIdentificacion, RazonSocial, Nombres, Apellidos, NombreComercial,
                DireccionFiscal, CodigoUbigeo, CorreoComprobantes, Telefono, CondicionPago, DiasCredito, AgenteRetencion, Activo, UsuarioRegistro)
            VALUES (@Codigo, @TipoEntidad, @TipoIdentificacion, @NumeroIdentificacion, @RazonSocial, @Nombres, @Apellidos, @NombreComercial,
                @DireccionFiscal, @CodigoUbigeo, @CorreoComprobantes, @Telefono, @CondicionPago, @DiasCredito, @AgenteRetencion, @Activo, @UsuarioId);
            SET @Id = CONVERT(BIGINT, SCOPE_IDENTITY());
        END
        ELSE
            UPDATE dbo.Cliente SET TipoEntidad = @TipoEntidad, TipoIdentificacion = @TipoIdentificacion, NumeroIdentificacion = @NumeroIdentificacion,
                RazonSocial = @RazonSocial, Nombres = @Nombres, Apellidos = @Apellidos, NombreComercial = @NombreComercial, DireccionFiscal = @DireccionFiscal,
                CodigoUbigeo = @CodigoUbigeo, CorreoComprobantes = @CorreoComprobantes, Telefono = @Telefono, CondicionPago = @CondicionPago,
                DiasCredito = @DiasCredito, AgenteRetencion = @AgenteRetencion, Activo = @Activo,
                FechaActualizacion = SYSUTCDATETIME(), UsuarioActualizacion = @UsuarioId
            WHERE ClienteId = @Id;
        SELECT @Posterior = (SELECT posterior.Codigo, posterior.TipoEntidad, posterior.TipoIdentificacion, posterior.NumeroIdentificacion, posterior.RazonSocial,
                posterior.Nombres, posterior.Apellidos, posterior.NombreComercial, posterior.DireccionFiscal, posterior.CodigoUbigeo, posterior.CorreoComprobantes,
                posterior.Telefono, posterior.CondicionPago, posterior.DiasCredito, posterior.AgenteRetencion, posterior.Activo
                FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES)
        FROM dbo.Cliente AS posterior WHERE posterior.ClienteId = @Id;
        DECLARE @EstadoAnterior NVARCHAR(40) = JSON_VALUE(@Anterior, N'$.Activo'), @EstadoNuevo NVARCHAR(40) = JSON_VALUE(@Posterior, N'$.Activo');
        DECLARE @Cambios NVARCHAR(MAX) = (SELECT JSON_QUERY(@Anterior) AS Anterior, JSON_QUERY(@Posterior) AS Nuevo FOR JSON PATH, WITHOUT_ARRAY_WRAPPER);
        DECLARE @Accion NVARCHAR(60) = CASE WHEN @Anterior IS NULL THEN N'CREAR' WHEN COALESCE(@EstadoAnterior, N'') <> COALESCE(@EstadoNuevo, N'') THEN N'CAMBIAR_ESTADO' ELSE N'ACTUALIZAR' END;
        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @Id);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'Cliente', @RegistroId, @Accion, @EstadoAnterior, @EstadoNuevo, NULL, NULL, @Cambios;
        COMMIT TRANSACTION;
        SELECT @Id AS Id;
    END TRY
    BEGIN CATCH
        IF @Propia = 1 AND XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
