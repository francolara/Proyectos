-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Crea o edita un producto o servicio (código manual o automático PRD-00001), con detracción, concurrencia y auditoría.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_MantProductoServicio_Guardar
    @UsuarioId NVARCHAR(128), @CorrelacionId UNIQUEIDENTIFIER, @Datos NVARCHAR(MAX),
    @Id BIGINT = NULL, @VersionOriginal BINARY(8) = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT = 0;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, CASE WHEN @Id IS NULL THEN N'PRODUCTOS.CREAR' ELSE N'PRODUCTOS.MODIFICAR' END) = 0
            THROW 51700, N'[ADM_PERMISO] No tiene permiso para esta acción.', 1;
        IF @@TRANCOUNT <> 0 THROW 51202, N'[ADM_VALIDACION] La operación administra su transacción.', 1;
        IF ISJSON(@Datos) <> 1 THROW 51203, N'[ADM_VALIDACION] Datos no válidos.', 1;
        IF EXISTS (SELECT 1 FROM OPENJSON(@Datos) AS campo INNER JOIN (VALUES (N'Codigo', 40), (N'Tipo', 10), (N'Descripcion', 250),
                (N'DescripcionLarga', 4000), (N'UnidadMedida', 3), (N'AfectacionIGV', 2), (N'Moneda', 3), (N'Modalidad', 10), (N'CodigoDetraccion', 3)) AS limite(Nombre, Largo)
            ON limite.Nombre = campo.[key] COLLATE DATABASE_DEFAULT WHERE LEN(campo.value) > limite.Largo)
            THROW 51204, N'[ADM_VALIDACION] Un campo supera su longitud permitida.', 1;
        DECLARE @Codigo NVARCHAR(40) = UPPER(NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Codigo'))), N'')),
            @Tipo NVARCHAR(10) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Tipo'))), N''),
            @Descripcion NVARCHAR(250) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Descripcion'))), N''),
            @DescripcionLarga NVARCHAR(4000) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.DescripcionLarga'))), N''),
            @UnidadMedida NVARCHAR(3) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.UnidadMedida'))), N''),
            @AfectacionIGV CHAR(2) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.AfectacionIGV'))), N''),
            @PrecioReferencial DECIMAL(14,4) = TRY_CONVERT(DECIMAL(14,4), JSON_VALUE(@Datos, N'$.PrecioReferencial')),
            @Moneda NVARCHAR(3) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Moneda'))), N''),
            @PrecioIncluyeIGV BIT = COALESCE(TRY_CONVERT(BIT, JSON_VALUE(@Datos, N'$.PrecioIncluyeIGV')), 0),
            @Modalidad NVARCHAR(10) = COALESCE(NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Modalidad'))), N''), N'FIJO'),
            @AfectoDetraccion BIT = COALESCE(TRY_CONVERT(BIT, JSON_VALUE(@Datos, N'$.AfectoDetraccion')), 0),
            @CodigoDetraccion CHAR(3) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.CodigoDetraccion'))), N''),
            @Activo BIT = TRY_CONVERT(BIT, JSON_VALUE(@Datos, N'$.Activo'));
        IF @Tipo IS NULL OR @Tipo NOT IN (N'BIEN', N'SERVICIO') THROW 51205, N'[ADM_VALIDACION] Selecciona si es un bien o un servicio.', 1;
        IF @Descripcion IS NULL THROW 51205, N'[ADM_VALIDACION] Completa la descripción.', 1;
        IF @Activo IS NULL THROW 51205, N'[ADM_VALIDACION] Indica si está activo.', 1;
        IF @Codigo IS NOT NULL AND @Codigo COLLATE Latin1_General_100_BIN2 LIKE N'%[^A-Z0-9._-]%'
            THROW 51204, N'[ADM_VALIDACION] El código solo admite letras, números, punto y guiones.', 1;
        IF NOT EXISTS (SELECT 1 FROM dbo.CatSunatUnidadMedida AS unidad WHERE unidad.Codigo = @UnidadMedida AND unidad.Activo = 1)
            THROW 51205, N'[ADM_VALIDACION] Selecciona la unidad de medida.', 1;
        IF NOT EXISTS (SELECT 1 FROM dbo.CatSunatAfectacionIGV AS afectacion WHERE afectacion.Codigo = @AfectacionIGV AND afectacion.Activo = 1 AND afectacion.Onerosa = 1)
            THROW 51205, N'[ADM_VALIDACION] Selecciona la afectación del IGV.', 1;
        IF NOT EXISTS (SELECT 1 FROM dbo.Moneda AS moneda WHERE moneda.Codigo = @Moneda)
            THROW 51205, N'[ADM_VALIDACION] Selecciona la moneda del precio.', 1;
        IF @Modalidad NOT IN (N'FIJO', N'HORA', N'MENSUAL') THROW 51205, N'[ADM_VALIDACION] Selecciona la modalidad.', 1;
        IF @PrecioReferencial < 0 THROW 51204, N'[ADM_VALIDACION] El precio no puede ser negativo.', 1;
        IF @AfectoDetraccion = 0 SET @CodigoDetraccion = NULL;
        ELSE IF NOT EXISTS (SELECT 1 FROM dbo.CatSunatDetraccion AS detraccion WHERE detraccion.Codigo = @CodigoDetraccion AND detraccion.Activo = 1)
            THROW 51205, N'[ADM_VALIDACION] Selecciona el código de detracción.', 1;
        BEGIN TRANSACTION;
        SET @Propia = 1;
        DECLARE @Anterior NVARCHAR(MAX), @Posterior NVARCHAR(MAX);
        IF @Id IS NOT NULL
        BEGIN
            SELECT @Anterior = (SELECT anterior.Codigo, anterior.Tipo, anterior.Descripcion, anterior.DescripcionLarga, anterior.UnidadMedida, anterior.AfectacionIGV,
                    anterior.PrecioReferencial, anterior.Moneda, anterior.PrecioIncluyeIGV, anterior.Modalidad, anterior.AfectoDetraccion, anterior.CodigoDetraccion, anterior.Activo
                    FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES)
            FROM dbo.ProductoServicio AS anterior WITH (UPDLOCK, HOLDLOCK)
            WHERE anterior.ProductoId = @Id AND anterior.VersionFila = @VersionOriginal;
            IF @Anterior IS NULL THROW 51209, N'[ADM_CONCURRENCIA] El registro cambió o ya no existe. Vuelve a consultarlo.', 1;
            IF @Activo <> TRY_CONVERT(BIT, JSON_VALUE(@Anterior, N'$.Activo')) AND dbo.fn_AdmPermiso(@UsuarioId, N'PRODUCTOS.ACTIVAR') = 0
                THROW 51700, N'[ADM_PERMISO] No tiene permiso para activar o desactivar productos y servicios.', 1;
            SET @Codigo = COALESCE(@Codigo, JSON_VALUE(@Anterior, N'$.Codigo'));
        END
        ELSE IF @Codigo IS NULL
        BEGIN
            DECLARE @Bloqueo INT, @Siguiente BIGINT, @Texto NVARCHAR(20);
            EXEC @Bloqueo = sys.sp_getapplock @Resource = N'ADM:Codigo:Producto', @LockMode = N'Exclusive', @LockOwner = N'Transaction', @LockTimeout = 10000;
            IF @Bloqueo < 0 THROW 51224, N'[ADM_VALIDACION] No se pudo asignar el código. Inténtalo nuevamente.', 1;
            WHILE 1 = 1
            BEGIN
                SET @Siguiente = NEXT VALUE FOR dbo.SecuenciaCodigoProducto;
                SET @Texto = CONVERT(NVARCHAR(20), @Siguiente);
                SET @Codigo = N'PRD-' + CASE WHEN LEN(@Texto) < 5 THEN REPLICATE(N'0', 5 - LEN(@Texto)) ELSE N'' END + @Texto;
                IF NOT EXISTS (SELECT 1 FROM dbo.ProductoServicio AS existente WITH (UPDLOCK, HOLDLOCK) WHERE existente.Codigo = @Codigo) BREAK;
            END;
        END;
        IF EXISTS (SELECT 1 FROM dbo.ProductoServicio AS otro WHERE otro.Codigo = @Codigo AND (@Id IS NULL OR otro.ProductoId <> @Id))
            THROW 51210, N'[ADM_VALIDACION] Ya existe un producto o servicio con ese código.', 1;
        IF @Id IS NULL
        BEGIN
            INSERT INTO dbo.ProductoServicio (Codigo, Tipo, Descripcion, DescripcionLarga, UnidadMedida, AfectacionIGV, PrecioReferencial, Moneda,
                PrecioIncluyeIGV, Modalidad, AfectoDetraccion, CodigoDetraccion, Activo, UsuarioRegistro)
            VALUES (@Codigo, @Tipo, @Descripcion, @DescripcionLarga, @UnidadMedida, @AfectacionIGV, @PrecioReferencial, @Moneda,
                @PrecioIncluyeIGV, @Modalidad, @AfectoDetraccion, @CodigoDetraccion, @Activo, @UsuarioId);
            SET @Id = CONVERT(BIGINT, SCOPE_IDENTITY());
        END
        ELSE
            UPDATE dbo.ProductoServicio SET Codigo = @Codigo, Tipo = @Tipo, Descripcion = @Descripcion, DescripcionLarga = @DescripcionLarga,
                UnidadMedida = @UnidadMedida, AfectacionIGV = @AfectacionIGV, PrecioReferencial = @PrecioReferencial, Moneda = @Moneda,
                PrecioIncluyeIGV = @PrecioIncluyeIGV, Modalidad = @Modalidad, AfectoDetraccion = @AfectoDetraccion, CodigoDetraccion = @CodigoDetraccion,
                Activo = @Activo, FechaActualizacion = SYSUTCDATETIME(), UsuarioActualizacion = @UsuarioId
            WHERE ProductoId = @Id;
        SELECT @Posterior = (SELECT posterior.Codigo, posterior.Tipo, posterior.Descripcion, posterior.DescripcionLarga, posterior.UnidadMedida, posterior.AfectacionIGV,
                posterior.PrecioReferencial, posterior.Moneda, posterior.PrecioIncluyeIGV, posterior.Modalidad, posterior.AfectoDetraccion, posterior.CodigoDetraccion, posterior.Activo
                FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES)
        FROM dbo.ProductoServicio AS posterior WHERE posterior.ProductoId = @Id;
        DECLARE @EstadoAnterior NVARCHAR(40) = JSON_VALUE(@Anterior, N'$.Activo'), @EstadoNuevo NVARCHAR(40) = JSON_VALUE(@Posterior, N'$.Activo');
        DECLARE @Cambios NVARCHAR(MAX) = (SELECT JSON_QUERY(@Anterior) AS Anterior, JSON_QUERY(@Posterior) AS Nuevo FOR JSON PATH, WITHOUT_ARRAY_WRAPPER);
        DECLARE @Accion NVARCHAR(60) = CASE WHEN @Anterior IS NULL THEN N'CREAR' WHEN COALESCE(@EstadoAnterior, N'') <> COALESCE(@EstadoNuevo, N'') THEN N'CAMBIAR_ESTADO' ELSE N'ACTUALIZAR' END;
        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @Id);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'ProductoServicio', @RegistroId, @Accion, @EstadoAnterior, @EstadoNuevo, NULL, NULL, @Cambios;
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
