-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Modificado:    FRANCO LARA - 10/12/2026 | Sin reinicio anual el correlativo continúa y el número toma el año nuevo.
-- Description:   Crea una cotización (asigna el número con el correlativo bajo bloqueo) o edita la versión vigente en borrador.
--                Recibe cabecera, ítems, hitos y secciones en JSON; valida cliente, contacto, catálogos, importes y totales.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Cotizacion_Guardar
    @UsuarioId NVARCHAR(128), @CorrelacionId UNIQUEIDENTIFIER, @Datos NVARCHAR(MAX),
    @Id BIGINT = NULL, @VersionOriginal BINARY(8) = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT = 0;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, CASE WHEN @Id IS NULL THEN N'COTIZACIONES.CREAR' ELSE N'COTIZACIONES.MODIFICAR' END) = 0
            THROW 52000, N'[ADM_PERMISO] No tiene permiso para esta acción.', 1;
        IF @@TRANCOUNT <> 0 THROW 52002, N'[ADM_VALIDACION] La operación administra su transacción.', 1;
        IF ISJSON(@Datos) <> 1 THROW 52003, N'[ADM_VALIDACION] Datos no válidos.', 1;
        DECLARE @ClienteId BIGINT = TRY_CONVERT(BIGINT, JSON_VALUE(@Datos, N'$.ClienteId')),
            @ContactoId BIGINT = TRY_CONVERT(BIGINT, JSON_VALUE(@Datos, N'$.ContactoId')),
            @FechaEmision DATE = TRY_CONVERT(DATE, JSON_VALUE(@Datos, N'$.FechaEmision'), 23),
            @ValidezDias SMALLINT = TRY_CONVERT(SMALLINT, JSON_VALUE(@Datos, N'$.ValidezDias')),
            @Moneda NVARCHAR(3) = JSON_VALUE(@Datos, N'$.Moneda'),
            @PreciosIncluyenIGV BIT = COALESCE(TRY_CONVERT(BIT, JSON_VALUE(@Datos, N'$.PreciosIncluyenIGV')), 0),
            @Asunto NVARCHAR(250) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Asunto'))), N''),
            @Resumen NVARCHAR(4000) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Resumen'))), N''),
            @CondicionesPago NVARCHAR(1000) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.CondicionesPago'))), N''),
            @PlazoEntrega NVARCHAR(500) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.PlazoEntrega'))), N''),
            @Consideraciones NVARCHAR(MAX) = NULL,
            @NombreFirmante NVARCHAR(150) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.NombreFirmante'))), N''),
            @CargoFirmante NVARCHAR(150) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.CargoFirmante'))), N''),
            @Subtotal DECIMAL(14,2) = TRY_CONVERT(DECIMAL(14,2), JSON_VALUE(@Datos, N'$.Subtotal')),
            @Igv DECIMAL(14,2) = TRY_CONVERT(DECIMAL(14,2), JSON_VALUE(@Datos, N'$.Igv')),
            @Total DECIMAL(14,2) = TRY_CONVERT(DECIMAL(14,2), JSON_VALUE(@Datos, N'$.Total')),
            @TasaIGV DECIMAL(5,4);
        -- JSON_VALUE corta a 4000 caracteres: las consideraciones se leen con OPENJSON.
        SELECT @Consideraciones = NULLIF(LTRIM(RTRIM(campo.value)), N'') FROM OPENJSON(@Datos) AS campo WHERE campo.[key] = N'Consideraciones';
        IF NOT EXISTS (SELECT 1 FROM dbo.Cliente AS cliente WHERE cliente.ClienteId = @ClienteId AND cliente.Activo = 1)
            THROW 52005, N'[ADM_VALIDACION] Selecciona un cliente activo.', 1;
        IF @ContactoId IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.ContactoCliente AS contacto WHERE contacto.ContactoId = @ContactoId AND contacto.ClienteId = @ClienteId AND contacto.Activo = 1)
            THROW 52005, N'[ADM_VALIDACION] El contacto no pertenece al cliente o está inactivo.', 1;
        IF @FechaEmision IS NULL THROW 52005, N'[ADM_VALIDACION] Indica la fecha de emisión.', 1;
        IF @ValidezDias IS NULL OR @ValidezDias NOT BETWEEN 1 AND 365 THROW 52005, N'[ADM_VALIDACION] La validez debe estar entre 1 y 365 días.', 1;
        IF NOT EXISTS (SELECT 1 FROM dbo.Moneda AS moneda WHERE moneda.Codigo = @Moneda) THROW 52005, N'[ADM_VALIDACION] Selecciona la moneda.', 1;
        IF @Asunto IS NULL THROW 52005, N'[ADM_VALIDACION] Escribe el asunto de la cotización.', 1;
        SELECT @TasaIGV = tasa.Valor FROM dbo.TasaIGV AS tasa WHERE tasa.FechaDesde <= @FechaEmision AND (tasa.FechaHasta IS NULL OR tasa.FechaHasta > @FechaEmision);
        IF @TasaIGV IS NULL THROW 52006, N'[ADM_VALIDACION] No hay una tasa de IGV vigente para la fecha de emisión.', 1;

        DECLARE @Items TABLE (Orden SMALLINT IDENTITY(1,1), Seccion NVARCHAR(150), ProductoId BIGINT, Descripcion NVARCHAR(250), DescripcionLarga NVARCHAR(4000),
            Modalidad NVARCHAR(10), Cantidad DECIMAL(14,4), UnidadMedida NVARCHAR(3), PrecioUnitario DECIMAL(14,4), Importe DECIMAL(14,2),
            AfectacionIGV CHAR(2), CodigoDetraccion CHAR(3), Opcional BIT);
        INSERT INTO @Items (Seccion, ProductoId, Descripcion, DescripcionLarga, Modalidad, Cantidad, UnidadMedida, PrecioUnitario, Importe, AfectacionIGV, CodigoDetraccion, Opcional)
        SELECT NULLIF(LTRIM(RTRIM(item.Seccion)), N''), item.ProductoId, NULLIF(LTRIM(RTRIM(item.Descripcion)), N''), NULLIF(LTRIM(RTRIM(item.DescripcionLarga)), N''),
            item.Modalidad, item.Cantidad, item.UnidadMedida, item.PrecioUnitario, item.Importe, item.AfectacionIGV, NULLIF(item.CodigoDetraccion, N''), COALESCE(item.Opcional, 0)
        FROM OPENJSON(@Datos, N'$.Items') WITH (Seccion NVARCHAR(150), ProductoId BIGINT, Descripcion NVARCHAR(250), DescripcionLarga NVARCHAR(4000),
            Modalidad NVARCHAR(10), Cantidad DECIMAL(14,4), UnidadMedida NVARCHAR(3), PrecioUnitario DECIMAL(14,4), Importe DECIMAL(14,2),
            AfectacionIGV CHAR(2), CodigoDetraccion NVARCHAR(3), Opcional BIT) AS item;
        IF NOT EXISTS (SELECT 1 FROM @Items AS item WHERE item.Opcional = 0) THROW 52007, N'[ADM_VALIDACION] Agrega al menos un ítem que no sea opcional.', 1;
        IF (SELECT COUNT(1) FROM @Items) > 200 THROW 52007, N'[ADM_VALIDACION] La cotización admite hasta 200 ítems.', 1;
        IF EXISTS (SELECT 1 FROM @Items AS item WHERE item.Descripcion IS NULL OR item.Cantidad IS NULL OR item.Cantidad <= 0 OR item.PrecioUnitario IS NULL OR item.PrecioUnitario < 0
                OR item.Importe IS NULL OR ABS(item.Importe - ROUND(item.Cantidad * item.PrecioUnitario, 2)) > 0.01 OR item.Modalidad NOT IN (N'FIJO', N'HORA', N'MENSUAL'))
            THROW 52007, N'[ADM_VALIDACION] Revisa la descripción, cantidad, precio e importe de cada ítem.', 1;
        IF EXISTS (SELECT 1 FROM @Items AS item WHERE NOT EXISTS (SELECT 1 FROM dbo.CatSunatUnidadMedida AS unidad WHERE unidad.Codigo = item.UnidadMedida AND unidad.Activo = 1)
                OR NOT EXISTS (SELECT 1 FROM dbo.CatSunatAfectacionIGV AS afectacion WHERE afectacion.Codigo = item.AfectacionIGV AND afectacion.Onerosa = 1)
                OR (item.CodigoDetraccion IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.CatSunatDetraccion AS detraccion WHERE detraccion.Codigo = item.CodigoDetraccion))
                OR (item.ProductoId IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.ProductoServicio AS producto WHERE producto.ProductoId = item.ProductoId)))
            THROW 52007, N'[ADM_VALIDACION] Un ítem tiene unidad, afectación, detracción o producto no válidos.', 1;
        DECLARE @SumaImportes DECIMAL(14,2) = (SELECT SUM(item.Importe) FROM @Items AS item WHERE item.Opcional = 0);
        IF @Subtotal IS NULL OR @Igv IS NULL OR @Total IS NULL OR @Subtotal + @Igv <> @Total
            OR (@PreciosIncluyenIGV = 1 AND @Total <> @SumaImportes) OR (@PreciosIncluyenIGV = 0 AND @Subtotal <> @SumaImportes)
            THROW 52008, N'[ADM_VALIDACION] Los totales no cuadran con los ítems. Vuelve a calcular.', 1;
        DECLARE @CodigoDetraccion CHAR(3) = (SELECT TOP (1) item.CodigoDetraccion FROM @Items AS item
            INNER JOIN dbo.CatSunatDetraccion AS detraccion ON detraccion.Codigo = item.CodigoDetraccion
            WHERE item.Opcional = 0 ORDER BY detraccion.Porcentaje DESC, item.CodigoDetraccion);

        DECLARE @Hitos TABLE (Orden SMALLINT IDENTITY(1,1), Descripcion NVARCHAR(250), Porcentaje DECIMAL(5,2));
        INSERT INTO @Hitos (Descripcion, Porcentaje)
        SELECT NULLIF(LTRIM(RTRIM(hito.Descripcion)), N''), hito.Porcentaje
        FROM OPENJSON(@Datos, N'$.Hitos') WITH (Descripcion NVARCHAR(250), Porcentaje DECIMAL(5,2)) AS hito;
        IF EXISTS (SELECT 1 FROM @Hitos AS hito WHERE hito.Descripcion IS NULL OR hito.Porcentaje IS NULL OR hito.Porcentaje <= 0 OR hito.Porcentaje > 100)
            THROW 52009, N'[ADM_VALIDACION] Cada hito necesita descripción y un porcentaje entre 0 y 100.', 1;
        IF EXISTS (SELECT 1 FROM @Hitos) AND (SELECT SUM(hito.Porcentaje) FROM @Hitos AS hito) <> 100
            THROW 52009, N'[ADM_VALIDACION] Los hitos de pago deben sumar 100 %.', 1;

        DECLARE @Secciones TABLE (Orden SMALLINT IDENTITY(1,1), Titulo NVARCHAR(150), Contenido NVARCHAR(4000));
        INSERT INTO @Secciones (Titulo, Contenido)
        SELECT NULLIF(LTRIM(RTRIM(seccion.Titulo)), N''), NULLIF(LTRIM(RTRIM(seccion.Contenido)), N'')
        FROM OPENJSON(@Datos, N'$.Secciones') WITH (Titulo NVARCHAR(150), Contenido NVARCHAR(4000)) AS seccion;
        DELETE FROM @Secciones WHERE Titulo IS NULL AND Contenido IS NULL;
        IF EXISTS (SELECT 1 FROM @Secciones AS seccion WHERE seccion.Titulo IS NULL OR seccion.Contenido IS NULL)
            THROW 52010, N'[ADM_VALIDACION] Cada sección necesita título y contenido.', 1;

        BEGIN TRANSACTION;
        SET @Propia = 1;
        DECLARE @Numero NVARCHAR(30), @Version SMALLINT = 1, @Anterior NVARCHAR(MAX), @Accion NVARCHAR(60);
        IF @Id IS NULL
        BEGIN
            DECLARE @Prefijo NVARCHAR(10), @IncluyeAnio BIT, @ReiniciaAnual BIT, @Digitos TINYINT, @AnioCorrelativo SMALLINT, @Ultimo BIGINT,
                @AnioActual SMALLINT = YEAR(@FechaEmision);
            SELECT @Prefijo = correlativo.Prefijo, @IncluyeAnio = correlativo.IncluyeAnio, @ReiniciaAnual = correlativo.ReiniciaAnual,
                @Digitos = correlativo.Digitos, @AnioCorrelativo = correlativo.Anio, @Ultimo = correlativo.Ultimo
            FROM dbo.CotizacionCorrelativo AS correlativo WITH (UPDLOCK, HOLDLOCK) WHERE correlativo.Id = 1;
            IF @Prefijo IS NULL THROW 52011, N'[ADM_VALIDACION] Configura el correlativo de cotizaciones.', 1;
            -- Al cambiar de año el número toma el año nuevo; el contador vuelve a 1 solo si ReiniciaAnual = 1.
            IF @AnioActual > @AnioCorrelativo BEGIN IF @ReiniciaAnual = 1 SET @Ultimo = 0; SET @AnioCorrelativo = @AnioActual; END;
            WHILE 1 = 1
            BEGIN
                SET @Ultimo += 1;
                IF LEN(CONVERT(NVARCHAR(20), @Ultimo)) > @Digitos THROW 52011, N'[ADM_VALIDACION] El correlativo superó los dígitos configurados. Ajusta su formato.', 1;
                SET @Numero = CONCAT(@Prefijo, N'-', CASE WHEN @IncluyeAnio = 1 THEN CONCAT(@AnioCorrelativo, N'-') ELSE N'' END,
                    RIGHT(REPLICATE(N'0', @Digitos) + CONVERT(NVARCHAR(20), @Ultimo), @Digitos));
                IF NOT EXISTS (SELECT 1 FROM dbo.Cotizacion AS existente WITH (UPDLOCK, HOLDLOCK) WHERE existente.Numero = @Numero) BREAK;
            END;
            UPDATE dbo.CotizacionCorrelativo SET Ultimo = @Ultimo, Anio = @AnioCorrelativo WHERE Id = 1;
            INSERT INTO dbo.Cotizacion (Numero, Version, Vigente, Estado, ClienteId, ContactoId, FechaEmision, ValidezDias, Moneda, PreciosIncluyenIGV, TasaIGV,
                Asunto, Resumen, CondicionesPago, PlazoEntrega, Consideraciones, NombreFirmante, CargoFirmante, Subtotal, Igv, Total, CodigoDetraccion, UsuarioRegistro)
            VALUES (@Numero, 1, 1, N'BORRADOR', @ClienteId, @ContactoId, @FechaEmision, @ValidezDias, @Moneda, @PreciosIncluyenIGV, @TasaIGV,
                @Asunto, @Resumen, @CondicionesPago, @PlazoEntrega, @Consideraciones, @NombreFirmante, @CargoFirmante, @Subtotal, @Igv, @Total, @CodigoDetraccion, @UsuarioId);
            SET @Id = CONVERT(BIGINT, SCOPE_IDENTITY());
            SET @Accion = N'CREAR';
        END
        ELSE
        BEGIN
            SELECT @Anterior = (SELECT anterior.Numero, anterior.Version, anterior.ClienteId, anterior.ContactoId, anterior.FechaEmision, anterior.ValidezDias, anterior.Moneda,
                    anterior.PreciosIncluyenIGV, anterior.Asunto, anterior.Subtotal, anterior.Igv, anterior.Total FOR JSON PATH, WITHOUT_ARRAY_WRAPPER),
                @Numero = anterior.Numero, @Version = anterior.Version
            FROM dbo.Cotizacion AS anterior WITH (UPDLOCK, HOLDLOCK)
            WHERE anterior.CotizacionId = @Id AND anterior.VersionFila = @VersionOriginal;
            IF @Anterior IS NULL THROW 52012, N'[ADM_CONCURRENCIA] La cotización cambió o ya no existe. Vuelve a consultarla.', 1;
            IF NOT EXISTS (SELECT 1 FROM dbo.Cotizacion AS actual WHERE actual.CotizacionId = @Id AND actual.Vigente = 1 AND actual.Estado = N'BORRADOR')
                THROW 52013, N'[ADM_VALIDACION] Solo se edita la versión vigente en borrador. Crea una nueva versión para cambiarla.', 1;
            UPDATE dbo.Cotizacion SET ClienteId = @ClienteId, ContactoId = @ContactoId, FechaEmision = @FechaEmision, ValidezDias = @ValidezDias, Moneda = @Moneda,
                PreciosIncluyenIGV = @PreciosIncluyenIGV, TasaIGV = @TasaIGV, Asunto = @Asunto, Resumen = @Resumen, CondicionesPago = @CondicionesPago,
                PlazoEntrega = @PlazoEntrega, Consideraciones = @Consideraciones, NombreFirmante = @NombreFirmante, CargoFirmante = @CargoFirmante,
                Subtotal = @Subtotal, Igv = @Igv, Total = @Total, CodigoDetraccion = @CodigoDetraccion,
                FechaActualizacion = SYSUTCDATETIME(), UsuarioActualizacion = @UsuarioId
            WHERE CotizacionId = @Id;
            DELETE FROM dbo.CotizacionItem WHERE CotizacionId = @Id;
            DELETE FROM dbo.CotizacionHito WHERE CotizacionId = @Id;
            DELETE FROM dbo.CotizacionSeccion WHERE CotizacionId = @Id;
            SET @Accion = N'ACTUALIZAR';
        END;
        INSERT INTO dbo.CotizacionItem (CotizacionId, Orden, Seccion, ProductoId, Descripcion, DescripcionLarga, Modalidad, Cantidad, UnidadMedida, PrecioUnitario,
            Importe, AfectacionIGV, CodigoDetraccion, Opcional)
        SELECT @Id, item.Orden, item.Seccion, item.ProductoId, item.Descripcion, item.DescripcionLarga, item.Modalidad, item.Cantidad, item.UnidadMedida,
            item.PrecioUnitario, item.Importe, item.AfectacionIGV, item.CodigoDetraccion, item.Opcional FROM @Items AS item;
        INSERT INTO dbo.CotizacionHito (CotizacionId, Orden, Descripcion, Porcentaje)
        SELECT @Id, hito.Orden, hito.Descripcion, hito.Porcentaje FROM @Hitos AS hito;
        INSERT INTO dbo.CotizacionSeccion (CotizacionId, Orden, Titulo, Contenido)
        SELECT @Id, ROW_NUMBER() OVER (ORDER BY seccion.Orden), seccion.Titulo, seccion.Contenido FROM @Secciones AS seccion;
        DECLARE @Posterior NVARCHAR(MAX) = (SELECT posterior.Numero, posterior.Version, posterior.ClienteId, posterior.ContactoId, posterior.FechaEmision, posterior.ValidezDias,
                posterior.Moneda, posterior.PreciosIncluyenIGV, posterior.Asunto, posterior.Subtotal, posterior.Igv, posterior.Total
                FROM dbo.Cotizacion AS posterior WHERE posterior.CotizacionId = @Id FOR JSON PATH, WITHOUT_ARRAY_WRAPPER);
        DECLARE @Cambios NVARCHAR(MAX) = (SELECT JSON_QUERY(@Anterior) AS Anterior, JSON_QUERY(@Posterior) AS Nuevo FOR JSON PATH, WITHOUT_ARRAY_WRAPPER);
        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @Id);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'Cotizacion', @RegistroId, @Accion, NULL, N'BORRADOR', NULL, NULL, @Cambios;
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
