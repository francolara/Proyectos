-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Crea la siguiente versión (v2, v3...) de una cotización copiando ítems, hitos y secciones; la anterior queda como reemplazada.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_Cotizacion_NuevaVersion
    @UsuarioId NVARCHAR(128), @CorrelacionId UNIQUEIDENTIFIER, @Id BIGINT, @VersionOriginal BINARY(8)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT = 0;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'COTIZACIONES.MODIFICAR') = 0
            THROW 52000, N'[ADM_PERMISO] No tiene permiso para crear versiones.', 1;
        IF @@TRANCOUNT <> 0 THROW 52002, N'[ADM_VALIDACION] La operación administra su transacción.', 1;
        BEGIN TRANSACTION;
        SET @Propia = 1;
        DECLARE @Estado NVARCHAR(12), @Numero NVARCHAR(30), @Version SMALLINT;
        SELECT @Estado = c.Estado, @Numero = c.Numero, @Version = c.Version FROM dbo.Cotizacion AS c WITH (UPDLOCK, HOLDLOCK)
        WHERE c.CotizacionId = @Id AND c.VersionFila = @VersionOriginal AND c.Vigente = 1;
        IF @Estado IS NULL THROW 52012, N'[ADM_CONCURRENCIA] La cotización cambió o no es la versión vigente. Vuelve a consultarla.', 1;
        IF @Estado IN (N'BORRADOR', N'ACEPTADA', N'FACTURADA')
            THROW 52022, N'[ADM_VALIDACION] Solo se versiona una cotización enviada, rechazada o vencida. Un borrador se edita directamente.', 1;
        DECLARE @Hoy DATE = CONVERT(DATE, SYSDATETIMEOFFSET() AT TIME ZONE N'SA Pacific Standard Time'), @Tasa DECIMAL(5,4);
        SELECT @Tasa = tasa.Valor FROM dbo.TasaIGV AS tasa WHERE tasa.FechaDesde <= @Hoy AND (tasa.FechaHasta IS NULL OR tasa.FechaHasta > @Hoy);
        UPDATE dbo.Cotizacion SET Vigente = 0, Estado = N'REEMPLAZADA', FechaActualizacion = SYSUTCDATETIME(), UsuarioActualizacion = @UsuarioId WHERE CotizacionId = @Id;
        INSERT INTO dbo.Cotizacion (Numero, Version, Vigente, Estado, ClienteId, ContactoId, FechaEmision, ValidezDias, Moneda, PreciosIncluyenIGV, TasaIGV,
            Asunto, Resumen, CondicionesPago, PlazoEntrega, Consideraciones, NombreFirmante, CargoFirmante, Subtotal, Igv, Total, CodigoDetraccion, UsuarioRegistro)
        SELECT c.Numero, c.Version + 1, 1, N'BORRADOR', c.ClienteId, c.ContactoId, @Hoy, c.ValidezDias, c.Moneda, c.PreciosIncluyenIGV, COALESCE(@Tasa, c.TasaIGV),
            c.Asunto, c.Resumen, c.CondicionesPago, c.PlazoEntrega, c.Consideraciones, c.NombreFirmante, c.CargoFirmante, c.Subtotal, c.Igv, c.Total, c.CodigoDetraccion, @UsuarioId
        FROM dbo.Cotizacion AS c WHERE c.CotizacionId = @Id;
        DECLARE @NuevoId BIGINT = CONVERT(BIGINT, SCOPE_IDENTITY());
        INSERT INTO dbo.CotizacionItem (CotizacionId, Orden, Seccion, ProductoId, Descripcion, DescripcionLarga, Modalidad, Cantidad, UnidadMedida, PrecioUnitario,
            Importe, AfectacionIGV, CodigoDetraccion, Opcional)
        SELECT @NuevoId, item.Orden, item.Seccion, item.ProductoId, item.Descripcion, item.DescripcionLarga, item.Modalidad, item.Cantidad, item.UnidadMedida,
            item.PrecioUnitario, item.Importe, item.AfectacionIGV, item.CodigoDetraccion, item.Opcional
        FROM dbo.CotizacionItem AS item WHERE item.CotizacionId = @Id;
        INSERT INTO dbo.CotizacionHito (CotizacionId, Orden, Descripcion, Porcentaje)
        SELECT @NuevoId, hito.Orden, hito.Descripcion, hito.Porcentaje FROM dbo.CotizacionHito AS hito WHERE hito.CotizacionId = @Id;
        INSERT INTO dbo.CotizacionSeccion (CotizacionId, Orden, Titulo, Contenido)
        SELECT @NuevoId, seccion.Orden, seccion.Titulo, seccion.Contenido FROM dbo.CotizacionSeccion AS seccion WHERE seccion.CotizacionId = @Id;
        DECLARE @RegistroAnterior NVARCHAR(100) = CONVERT(NVARCHAR(100), @Id), @RegistroNuevo NVARCHAR(100) = CONVERT(NVARCHAR(100), @NuevoId),
            @Detalle NVARCHAR(500) = CONCAT(N'Versión ', @Version + 1, N' creada desde la versión ', @Version, N'.');
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'Cotizacion', @RegistroAnterior, N'REEMPLAZAR_VERSION', @Estado, N'REEMPLAZADA', NULL, @Detalle, NULL;
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'Cotizacion', @RegistroNuevo, N'NUEVA_VERSION', NULL, N'BORRADOR', NULL, @Detalle, NULL;
        COMMIT TRANSACTION;
        SELECT @NuevoId AS Id;
    END TRY
    BEGIN CATCH
        IF @Propia = 1 AND XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
