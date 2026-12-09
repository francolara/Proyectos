-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Crea o edita un comprobante en borrador (factura, boleta o nota de crédito). Copia los datos del cliente,
--                valida serie, documento del adquirente, referencia de la nota de crédito, importes, detracción y cuotas.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Comprobante_Guardar
    @UsuarioId NVARCHAR(128), @CorrelacionId UNIQUEIDENTIFIER, @Datos NVARCHAR(MAX),
    @Id BIGINT = NULL, @VersionOriginal BINARY(8) = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT = 0;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, CASE WHEN @Id IS NULL THEN N'COMPROBANTES.CREAR' ELSE N'COMPROBANTES.MODIFICAR' END) = 0
            THROW 53000, N'[ADM_PERMISO] No tiene permiso para esta acción.', 1;
        IF @@TRANCOUNT <> 0 THROW 53002, N'[ADM_VALIDACION] La operación administra su transacción.', 1;
        IF ISJSON(@Datos) <> 1 THROW 53003, N'[ADM_VALIDACION] Datos no válidos.', 1;
        DECLARE @Tipo CHAR(2) = JSON_VALUE(@Datos, N'$.TipoComprobante'),
            @Serie NVARCHAR(4) = JSON_VALUE(@Datos, N'$.Serie'),
            @ClienteId BIGINT = TRY_CONVERT(BIGINT, JSON_VALUE(@Datos, N'$.ClienteId')),
            @ContactoId BIGINT = TRY_CONVERT(BIGINT, JSON_VALUE(@Datos, N'$.ContactoId')),
            @FechaEmision DATE = TRY_CONVERT(DATE, JSON_VALUE(@Datos, N'$.FechaEmision'), 23),
            @FechaVencimiento DATE = TRY_CONVERT(DATE, JSON_VALUE(@Datos, N'$.FechaVencimiento'), 23),
            @Moneda NVARCHAR(3) = JSON_VALUE(@Datos, N'$.Moneda'),
            @TipoCambio DECIMAL(10,4) = TRY_CONVERT(DECIMAL(10,4), JSON_VALUE(@Datos, N'$.TipoCambio')),
            @FormaPago NVARCHAR(10) = JSON_VALUE(@Datos, N'$.FormaPago'),
            @TipoOperacion CHAR(4) = JSON_VALUE(@Datos, N'$.TipoOperacion'),
            @OrdenCompra NVARCHAR(30) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.OrdenCompra'))), N''),
            @CotizacionId BIGINT = TRY_CONVERT(BIGINT, JSON_VALUE(@Datos, N'$.CotizacionId')),
            @Observaciones NVARCHAR(1000) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Observaciones'))), N''),
            @Gravadas DECIMAL(14,2) = TRY_CONVERT(DECIMAL(14,2), JSON_VALUE(@Datos, N'$.OperacionesGravadas')),
            @Exoneradas DECIMAL(14,2) = TRY_CONVERT(DECIMAL(14,2), JSON_VALUE(@Datos, N'$.OperacionesExoneradas')),
            @Inafectas DECIMAL(14,2) = TRY_CONVERT(DECIMAL(14,2), JSON_VALUE(@Datos, N'$.OperacionesInafectas')),
            @Igv DECIMAL(14,2) = TRY_CONVERT(DECIMAL(14,2), JSON_VALUE(@Datos, N'$.Igv')),
            @Total DECIMAL(14,2) = TRY_CONVERT(DECIMAL(14,2), JSON_VALUE(@Datos, N'$.Total')),
            @MontoLetras NVARCHAR(300) = JSON_VALUE(@Datos, N'$.MontoLetras'),
            @CodigoDetraccion CHAR(3) = NULLIF(JSON_VALUE(@Datos, N'$.CodigoDetraccion'), N''),
            @PorcentajeDetraccion DECIMAL(5,2) = TRY_CONVERT(DECIMAL(5,2), JSON_VALUE(@Datos, N'$.PorcentajeDetraccion')),
            @MontoDetraccion DECIMAL(14,2) = TRY_CONVERT(DECIMAL(14,2), JSON_VALUE(@Datos, N'$.MontoDetraccion')),
            @MontoNetoPendiente DECIMAL(14,2) = TRY_CONVERT(DECIMAL(14,2), JSON_VALUE(@Datos, N'$.MontoNetoPendiente')),
            @ReferenciaId BIGINT = TRY_CONVERT(BIGINT, JSON_VALUE(@Datos, N'$.ReferenciaComprobanteId')),
            @MotivoNC CHAR(2) = NULLIF(JSON_VALUE(@Datos, N'$.MotivoNotaCredito'), N''),
            @SustentoNC NVARCHAR(500) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.SustentoNotaCredito'))), N''),
            @Avisos NVARCHAR(1000) = NULLIF(JSON_VALUE(@Datos, N'$.Avisos'), N''),
            @TasaIGV DECIMAL(5,4), @CuentaDetraccion NVARCHAR(30), @TotalSoles DECIMAL(14,2);

        IF @Tipo NOT IN ('01', '03', '07') THROW 53005, N'[ADM_VALIDACION] Selecciona el tipo de comprobante.', 1;
        IF NOT EXISTS (SELECT 1 FROM dbo.SerieComprobante AS serie WHERE serie.Tipo = @Tipo AND serie.Serie = @Serie AND serie.Activo = 1)
            THROW 53005, N'[ADM_VALIDACION] La serie no está activa para este tipo de comprobante.', 1;
        IF @FechaEmision IS NULL THROW 53005, N'[ADM_VALIDACION] Indica la fecha de emisión.', 1;
        IF @FechaVencimiento IS NOT NULL AND @FechaVencimiento < @FechaEmision THROW 53005, N'[ADM_VALIDACION] El vencimiento no puede ser anterior a la emisión.', 1;
        IF NOT EXISTS (SELECT 1 FROM dbo.Moneda AS moneda WHERE moneda.Codigo = @Moneda) THROW 53005, N'[ADM_VALIDACION] Selecciona la moneda.', 1;
        IF @Moneda <> N'PEN' AND (@TipoCambio IS NULL OR @TipoCambio <= 0) THROW 53005, N'[ADM_VALIDACION] Registra el tipo de cambio del día para emitir en dólares.', 1;
        IF @FormaPago NOT IN (N'CONTADO', N'CREDITO') THROW 53005, N'[ADM_VALIDACION] Selecciona la forma de pago.', 1;
        IF @TipoOperacion NOT IN ('0101', '1001') THROW 53005, N'[ADM_VALIDACION] Tipo de operación no válido.', 1;
        SELECT @TasaIGV = tasa.Valor FROM dbo.TasaIGV AS tasa WHERE tasa.FechaDesde <= @FechaEmision AND (tasa.FechaHasta IS NULL OR tasa.FechaHasta > @FechaEmision);
        IF @TasaIGV IS NULL THROW 53006, N'[ADM_VALIDACION] No hay una tasa de IGV vigente para la fecha de emisión.', 1;

        DECLARE @DocTipo NVARCHAR(1), @DocNumero NVARCHAR(15), @Nombre NVARCHAR(300), @Direccion NVARCHAR(500), @Correo NVARCHAR(256);
        SELECT @DocTipo = cliente.TipoIdentificacion, @DocNumero = cliente.NumeroIdentificacion,
            @Nombre = CASE WHEN cliente.TipoEntidad = N'NATURAL' THEN CONCAT_WS(N' ', cliente.Nombres, cliente.Apellidos) ELSE cliente.RazonSocial END,
            @Direccion = NULLIF(CONCAT_WS(N' - ', NULLIF(cliente.DireccionFiscal, N''), ubicacion.Texto), N''), @Correo = cliente.CorreoComprobantes
        FROM dbo.Cliente AS cliente
        OUTER APPLY (SELECT CONCAT_WS(N' - ', distrito.Nombre, provincia.Nombre, departamento.Nombre) AS Texto
            FROM dbo.UbigeoDistritos AS distrito
            INNER JOIN dbo.UbigeoProvincias AS provincia ON provincia.CodigoProvincia = distrito.CodigoProvincia
            INNER JOIN dbo.UbigeoDepartamentos AS departamento ON departamento.CodigoDepartamento = distrito.CodigoDepartamento
            WHERE distrito.CodigoUbigeo = cliente.CodigoUbigeo) AS ubicacion
        WHERE cliente.ClienteId = @ClienteId AND cliente.Activo = 1;
        IF @Nombre IS NULL THROW 53007, N'[ADM_VALIDACION] Selecciona un cliente activo.', 1;
        IF @ContactoId IS NOT NULL
        BEGIN
            DECLARE @CorreoContacto NVARCHAR(256);
            SELECT @CorreoContacto = contacto.Correo FROM dbo.ContactoCliente AS contacto WHERE contacto.ContactoId = @ContactoId AND contacto.ClienteId = @ClienteId AND contacto.Activo = 1;
            IF @@ROWCOUNT = 0 THROW 53007, N'[ADM_VALIDACION] El contacto no pertenece al cliente o está inactivo.', 1;
            SET @Correo = COALESCE(@CorreoContacto, @Correo);
        END;
        SET @TotalSoles = CASE WHEN @Moneda = N'PEN' THEN @Total ELSE ROUND(@Total * @TipoCambio, 2) END;
        IF @Tipo = '01' AND @DocTipo <> N'6' THROW 53008, N'[ADM_VALIDACION] La factura requiere un cliente con RUC. Para personas sin RUC emite una boleta.', 1;
        IF LEFT(@Serie, 1) <> CASE WHEN @Tipo = '03' THEN N'B' WHEN @Tipo = '01' THEN N'F' ELSE LEFT(@Serie, 1) END
            THROW 53008, N'[ADM_VALIDACION] La serie no corresponde al tipo de comprobante.', 1;
        IF @Tipo = '03' AND @TotalSoles > 700 AND @DocTipo = N'0'
            THROW 53008, N'[ADM_VALIDACION] Una boleta mayor a S/ 700 requiere el DNI, carné de extranjería o RUC del cliente.', 1;

        -- Nota de crédito: referencia emitida del mismo cliente, misma moneda y serie de la misma familia (F/B).
        IF @Tipo = '07'
        BEGIN
            DECLARE @RefTipo CHAR(2), @RefSerie NVARCHAR(4), @RefTotal DECIMAL(14,2), @RefCliente BIGINT, @RefMoneda NVARCHAR(3), @RefTipoCambio DECIMAL(10,4), @Acreditado DECIMAL(14,2);
            SELECT @RefTipo = referencia.TipoComprobante, @RefSerie = referencia.Serie, @RefTotal = referencia.Total, @RefCliente = referencia.ClienteId,
                @RefMoneda = referencia.Moneda, @RefTipoCambio = referencia.TipoCambio
            FROM dbo.Comprobante AS referencia
            WHERE referencia.ComprobanteId = @ReferenciaId AND referencia.TipoComprobante IN ('01', '03') AND referencia.Estado IN (N'EMITIDO', N'ACEPTADO', N'OBSERVADO');
            IF @RefTipo IS NULL THROW 53009, N'[ADM_VALIDACION] Selecciona la factura o boleta emitida que modifica la nota de crédito.', 1;
            IF @MotivoNC IS NULL OR NOT EXISTS (SELECT 1 FROM dbo.CatSunatMotivoNotaCredito AS motivo WHERE motivo.Codigo = @MotivoNC)
                THROW 53009, N'[ADM_VALIDACION] Selecciona el motivo de la nota de crédito.', 1;
            IF @SustentoNC IS NULL THROW 53009, N'[ADM_VALIDACION] Describe el sustento de la nota de crédito.', 1;
            IF LEFT(@Serie, 1) <> LEFT(@RefSerie, 1) THROW 53009, N'[ADM_VALIDACION] La serie de la nota debe ser de la misma familia que el comprobante (F para facturas, B para boletas).', 1;
            IF @RefCliente <> @ClienteId OR @RefMoneda <> @Moneda THROW 53009, N'[ADM_VALIDACION] La nota de crédito debe tener el cliente y la moneda del comprobante que modifica.', 1;
            SELECT @Acreditado = COALESCE(SUM(nota.Total), 0) FROM dbo.Comprobante AS nota
            WHERE nota.ReferenciaComprobanteId = @ReferenciaId AND nota.TipoComprobante = '07' AND nota.Estado NOT IN (N'BORRADOR', N'RECHAZADO', N'ANULADO')
                AND (@Id IS NULL OR nota.ComprobanteId <> @Id);
            IF @Total > @RefTotal - @Acreditado THROW 53009, N'[ADM_VALIDACION] El total de la nota supera el saldo del comprobante que modifica.', 1;
            SET @TipoCambio = COALESCE(@RefTipoCambio, @TipoCambio);
        END
        ELSE IF @ReferenciaId IS NOT NULL OR @MotivoNC IS NOT NULL
            THROW 53009, N'[ADM_VALIDACION] Solo la nota de crédito referencia otro comprobante.', 1;

        IF @CotizacionId IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.Cotizacion AS cotizacion
            WHERE cotizacion.CotizacionId = @CotizacionId AND cotizacion.ClienteId = @ClienteId AND cotizacion.Estado IN (N'ACEPTADA', N'FACTURADA'))
            THROW 53010, N'[ADM_VALIDACION] La cotización vinculada debe estar aceptada y ser del mismo cliente.', 1;

        DECLARE @Items TABLE (Orden SMALLINT IDENTITY(1,1), ProductoId BIGINT, Codigo NVARCHAR(40), Descripcion NVARCHAR(500), UnidadMedida NVARCHAR(3),
            Cantidad DECIMAL(14,4), ValorUnitario DECIMAL(18,6), PrecioUnitario DECIMAL(18,6), AfectacionIGV CHAR(2), ValorVenta DECIMAL(14,2),
            Igv DECIMAL(14,2), Importe DECIMAL(14,2), CodigoDetraccion CHAR(3));
        INSERT INTO @Items (ProductoId, Codigo, Descripcion, UnidadMedida, Cantidad, ValorUnitario, PrecioUnitario, AfectacionIGV, ValorVenta, Igv, Importe, CodigoDetraccion)
        SELECT item.ProductoId, NULLIF(LTRIM(RTRIM(item.Codigo)), N''), NULLIF(LTRIM(RTRIM(item.Descripcion)), N''), item.UnidadMedida, item.Cantidad, item.ValorUnitario,
            item.PrecioUnitario, item.AfectacionIGV, item.ValorVenta, item.Igv, item.Importe, NULLIF(item.CodigoDetraccion, N'')
        FROM OPENJSON(@Datos, N'$.Items') WITH (ProductoId BIGINT, Codigo NVARCHAR(40), Descripcion NVARCHAR(500), UnidadMedida NVARCHAR(3), Cantidad DECIMAL(14,4),
            ValorUnitario DECIMAL(18,6), PrecioUnitario DECIMAL(18,6), AfectacionIGV CHAR(2), ValorVenta DECIMAL(14,2), Igv DECIMAL(14,2), Importe DECIMAL(14,2),
            CodigoDetraccion NVARCHAR(3)) AS item;
        IF NOT EXISTS (SELECT 1 FROM @Items) THROW 53011, N'[ADM_VALIDACION] Agrega al menos un ítem.', 1;
        IF (SELECT COUNT(1) FROM @Items) > 200 THROW 53011, N'[ADM_VALIDACION] El comprobante admite hasta 200 ítems.', 1;
        IF EXISTS (SELECT 1 FROM @Items AS item WHERE item.Descripcion IS NULL OR item.Cantidad IS NULL OR item.Cantidad <= 0 OR item.ValorUnitario IS NULL OR item.ValorUnitario < 0
                OR item.ValorVenta IS NULL OR item.Igv IS NULL OR item.Importe IS NULL OR ABS(item.ValorVenta + item.Igv - item.Importe) > 0.01)
            THROW 53011, N'[ADM_VALIDACION] Revisa la descripción, cantidad e importes de los ítems.', 1;
        IF EXISTS (SELECT 1 FROM @Items AS item LEFT JOIN dbo.CatSunatUnidadMedida AS unidad ON unidad.Codigo = item.UnidadMedida AND unidad.Activo = 1
                LEFT JOIN dbo.CatSunatAfectacionIGV AS afectacion ON afectacion.Codigo = item.AfectacionIGV AND afectacion.Activo = 1
                LEFT JOIN dbo.CatSunatDetraccion AS detraccion ON detraccion.Codigo = item.CodigoDetraccion AND detraccion.Activo = 1
                LEFT JOIN dbo.ProductoServicio AS producto ON producto.ProductoId = item.ProductoId
                WHERE unidad.Codigo IS NULL OR afectacion.Codigo IS NULL OR (item.CodigoDetraccion IS NOT NULL AND detraccion.Codigo IS NULL)
                    OR (item.ProductoId IS NOT NULL AND producto.ProductoId IS NULL))
            THROW 53011, N'[ADM_VALIDACION] Algún ítem tiene unidad, afectación, detracción o producto no válidos.', 1;
        IF ABS(@Gravadas - (SELECT COALESCE(SUM(item.ValorVenta), 0) FROM @Items AS item WHERE item.AfectacionIGV LIKE '1%')) > 0.01
            OR ABS(@Exoneradas - (SELECT COALESCE(SUM(item.ValorVenta), 0) FROM @Items AS item WHERE item.AfectacionIGV LIKE '2%')) > 0.01
            OR ABS(@Inafectas - (SELECT COALESCE(SUM(item.ValorVenta), 0) FROM @Items AS item WHERE item.AfectacionIGV LIKE '3%' OR item.AfectacionIGV = '40')) > 0.01
            OR ABS(@Igv - (SELECT SUM(item.Igv) FROM @Items AS item)) > 0.01
            OR @Total <> @Gravadas + @Exoneradas + @Inafectas + @Igv OR @Total <= 0
            THROW 53012, N'[ADM_VALIDACION] Los totales no coinciden con los ítems. Vuelve a calcular el comprobante.', 1;

        -- Detracción: solo factura, con cuenta del Banco de la Nación configurada.
        IF @CodigoDetraccion IS NOT NULL
        BEGIN
            IF @Tipo <> '01' THROW 53013, N'[ADM_VALIDACION] La detracción solo se informa en facturas.', 1;
            SELECT @CuentaDetraccion = empresa.CuentaDetraccion FROM dbo.ConfiguracionEmpresa AS empresa WHERE empresa.Id = 1;
            IF NULLIF(@CuentaDetraccion, N'') IS NULL THROW 53013, N'[ADM_VALIDACION] Registra la cuenta de detracciones del Banco de la Nación en los datos de la empresa.', 1;
            IF @TipoOperacion <> '1001' OR @MontoDetraccion IS NULL OR @MontoDetraccion <= 0 OR @PorcentajeDetraccion IS NULL
                THROW 53013, N'[ADM_VALIDACION] Revisa el cálculo de la detracción.', 1;
        END
        ELSE IF @TipoOperacion = '1001' OR @MontoDetraccion IS NOT NULL
            THROW 53013, N'[ADM_VALIDACION] El comprobante no tiene detracción.', 1;
        SET @MontoNetoPendiente = CASE WHEN @FormaPago = N'CREDITO' THEN COALESCE(@MontoNetoPendiente, @Total) ELSE NULL END;

        DECLARE @Cuotas TABLE (Numero SMALLINT IDENTITY(1,1), FechaVencimiento DATE, Monto DECIMAL(14,2));
        INSERT INTO @Cuotas (FechaVencimiento, Monto)
        SELECT TRY_CONVERT(DATE, cuota.FechaVencimiento, 23), cuota.Monto FROM OPENJSON(@Datos, N'$.Cuotas') WITH (FechaVencimiento NVARCHAR(10), Monto DECIMAL(14,2)) AS cuota
        ORDER BY TRY_CONVERT(DATE, cuota.FechaVencimiento, 23);
        IF @FormaPago = N'CONTADO' AND EXISTS (SELECT 1 FROM @Cuotas) THROW 53014, N'[ADM_VALIDACION] El pago al contado no tiene cuotas.', 1;
        IF @FormaPago = N'CREDITO'
        BEGIN
            IF @Tipo = '07' THROW 53014, N'[ADM_VALIDACION] La nota de crédito se registra al contado.', 1;
            IF NOT EXISTS (SELECT 1 FROM @Cuotas) THROW 53014, N'[ADM_VALIDACION] Registra al menos una cuota para el pago al crédito.', 1;
            IF EXISTS (SELECT 1 FROM @Cuotas AS cuota WHERE cuota.FechaVencimiento IS NULL OR cuota.FechaVencimiento <= @FechaEmision OR cuota.Monto IS NULL OR cuota.Monto <= 0)
                THROW 53014, N'[ADM_VALIDACION] Cada cuota necesita un monto y un vencimiento posterior a la emisión.', 1;
            IF (SELECT SUM(cuota.Monto) FROM @Cuotas AS cuota) <> @MontoNetoPendiente
                THROW 53014, N'[ADM_VALIDACION] Las cuotas deben sumar el monto neto pendiente de pago.', 1;
            SET @FechaVencimiento = (SELECT MAX(cuota.FechaVencimiento) FROM @Cuotas AS cuota);
        END;

        BEGIN TRANSACTION;
        SET @Propia = 1;
        DECLARE @Anterior NVARCHAR(MAX), @Accion NVARCHAR(60);
        IF @Id IS NULL
        BEGIN
            INSERT INTO dbo.Comprobante (TipoComprobante, Serie, Estado, FechaEmision, FechaVencimiento, ClienteId, ContactoId, ClienteTipoDocumento, ClienteNumeroDocumento,
                ClienteNombre, ClienteDireccion, ClienteCorreo, Moneda, TipoCambio, FormaPago, TipoOperacion, OrdenCompra, CotizacionId, Observaciones, TasaIGV,
                OperacionesGravadas, OperacionesExoneradas, OperacionesInafectas, Igv, Total, MontoLetras, CodigoDetraccion, PorcentajeDetraccion, MontoDetraccion,
                CuentaDetraccion, MontoNetoPendiente, ReferenciaComprobanteId, MotivoNotaCredito, SustentoNotaCredito, Avisos, UsuarioRegistro)
            VALUES (@Tipo, @Serie, N'BORRADOR', @FechaEmision, @FechaVencimiento, @ClienteId, @ContactoId, @DocTipo, @DocNumero, @Nombre, @Direccion, @Correo,
                @Moneda, @TipoCambio, @FormaPago, @TipoOperacion, @OrdenCompra, @CotizacionId, @Observaciones, @TasaIGV, @Gravadas, @Exoneradas, @Inafectas, @Igv,
                @Total, @MontoLetras, @CodigoDetraccion, @PorcentajeDetraccion, @MontoDetraccion, @CuentaDetraccion, @MontoNetoPendiente, @ReferenciaId, @MotivoNC,
                @SustentoNC, @Avisos, @UsuarioId);
            SET @Id = CONVERT(BIGINT, SCOPE_IDENTITY());
            SET @Accion = N'CREAR';
        END
        ELSE
        BEGIN
            SELECT @Anterior = (SELECT anterior.TipoComprobante, anterior.Serie, anterior.ClienteId, anterior.FechaEmision, anterior.Moneda, anterior.FormaPago,
                    anterior.Igv, anterior.Total, anterior.MontoDetraccion FOR JSON PATH, WITHOUT_ARRAY_WRAPPER)
            FROM dbo.Comprobante AS anterior WITH (UPDLOCK, HOLDLOCK)
            WHERE anterior.ComprobanteId = @Id AND anterior.VersionFila = @VersionOriginal;
            IF @Anterior IS NULL THROW 53015, N'[ADM_CONCURRENCIA] El comprobante cambió o ya no existe. Vuelve a consultarlo.', 1;
            IF NOT EXISTS (SELECT 1 FROM dbo.Comprobante AS actual WHERE actual.ComprobanteId = @Id AND actual.Estado = N'BORRADOR')
                THROW 53016, N'[ADM_VALIDACION] Solo se edita un comprobante en borrador. Un comprobante emitido se corrige con una nota de crédito.', 1;
            UPDATE dbo.Comprobante SET TipoComprobante = @Tipo, Serie = @Serie, FechaEmision = @FechaEmision, FechaVencimiento = @FechaVencimiento, ClienteId = @ClienteId,
                ContactoId = @ContactoId, ClienteTipoDocumento = @DocTipo, ClienteNumeroDocumento = @DocNumero, ClienteNombre = @Nombre, ClienteDireccion = @Direccion,
                ClienteCorreo = @Correo, Moneda = @Moneda, TipoCambio = @TipoCambio, FormaPago = @FormaPago, TipoOperacion = @TipoOperacion, OrdenCompra = @OrdenCompra,
                CotizacionId = @CotizacionId, Observaciones = @Observaciones, TasaIGV = @TasaIGV, OperacionesGravadas = @Gravadas, OperacionesExoneradas = @Exoneradas,
                OperacionesInafectas = @Inafectas, Igv = @Igv, Total = @Total, MontoLetras = @MontoLetras, CodigoDetraccion = @CodigoDetraccion,
                PorcentajeDetraccion = @PorcentajeDetraccion, MontoDetraccion = @MontoDetraccion, CuentaDetraccion = @CuentaDetraccion,
                MontoNetoPendiente = @MontoNetoPendiente, ReferenciaComprobanteId = @ReferenciaId, MotivoNotaCredito = @MotivoNC, SustentoNotaCredito = @SustentoNC,
                Avisos = @Avisos, FechaActualizacion = SYSUTCDATETIME(), UsuarioActualizacion = @UsuarioId
            WHERE ComprobanteId = @Id;
            DELETE FROM dbo.ComprobanteItem WHERE ComprobanteId = @Id;
            DELETE FROM dbo.ComprobanteCuota WHERE ComprobanteId = @Id;
            SET @Accion = N'ACTUALIZAR';
        END;
        INSERT INTO dbo.ComprobanteItem (ComprobanteId, Orden, ProductoId, Codigo, Descripcion, UnidadMedida, Cantidad, ValorUnitario, PrecioUnitario, AfectacionIGV,
            ValorVenta, Igv, Importe, CodigoDetraccion)
        SELECT @Id, item.Orden, item.ProductoId, item.Codigo, item.Descripcion, item.UnidadMedida, item.Cantidad, item.ValorUnitario, item.PrecioUnitario,
            item.AfectacionIGV, item.ValorVenta, item.Igv, item.Importe, item.CodigoDetraccion FROM @Items AS item;
        INSERT INTO dbo.ComprobanteCuota (ComprobanteId, Numero, FechaVencimiento, Monto)
        SELECT @Id, cuota.Numero, cuota.FechaVencimiento, cuota.Monto FROM @Cuotas AS cuota;
        DECLARE @Posterior NVARCHAR(MAX) = (SELECT posterior.TipoComprobante, posterior.Serie, posterior.ClienteId, posterior.FechaEmision, posterior.Moneda,
                posterior.FormaPago, posterior.Igv, posterior.Total, posterior.MontoDetraccion
                FROM dbo.Comprobante AS posterior WHERE posterior.ComprobanteId = @Id FOR JSON PATH, WITHOUT_ARRAY_WRAPPER);
        DECLARE @Cambios NVARCHAR(MAX) = (SELECT JSON_QUERY(@Anterior) AS Anterior, JSON_QUERY(@Posterior) AS Nuevo FOR JSON PATH, WITHOUT_ARRAY_WRAPPER);
        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @Id);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'Comprobante', @RegistroId, @Accion, NULL, N'BORRADOR', NULL, NULL, @Cambios;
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
