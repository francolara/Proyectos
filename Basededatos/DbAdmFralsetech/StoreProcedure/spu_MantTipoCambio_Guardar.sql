-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Registra o corrige el tipo de cambio de una fecha (una fila por fecha).
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_MantTipoCambio_Guardar
    @UsuarioId NVARCHAR(128), @CorrelacionId UNIQUEIDENTIFIER, @Datos NVARCHAR(MAX),
    @Id BIGINT = NULL, @VersionOriginal BINARY(8) = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT = 0;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, CASE WHEN @Id IS NULL THEN N'TIPO_CAMBIO.CREAR' ELSE N'TIPO_CAMBIO.MODIFICAR' END) = 0
            THROW 51700, N'[ADM_PERMISO] No tiene permiso para esta acción.', 1;
        IF @@TRANCOUNT <> 0 THROW 51202, N'[ADM_VALIDACION] La operación administra su transacción.', 1;
        IF ISJSON(@Datos) <> 1 THROW 51203, N'[ADM_VALIDACION] Datos no válidos.', 1;
        DECLARE @Fecha DATE = TRY_CONVERT(DATE, JSON_VALUE(@Datos, N'$.Fecha'), 23),
            @Compra DECIMAL(10,4) = TRY_CONVERT(DECIMAL(10,4), JSON_VALUE(@Datos, N'$.Compra')),
            @Venta DECIMAL(10,4) = TRY_CONVERT(DECIMAL(10,4), JSON_VALUE(@Datos, N'$.Venta')),
            @Fuente NVARCHAR(60) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Fuente'))), N'');
        IF @Fecha IS NULL OR @Fecha > CONVERT(DATE, SYSDATETIME()) THROW 51205, N'[ADM_VALIDACION] Indica una fecha válida que no sea futura.', 1;
        IF @Compra IS NULL OR @Venta IS NULL OR @Compra <= 0 OR @Venta <= 0 OR @Compra > 100 OR @Venta > 100
            THROW 51205, N'[ADM_VALIDACION] Ingresa compra y venta mayores a cero (hasta cuatro decimales).', 1;
        IF @Compra > @Venta THROW 51205, N'[ADM_VALIDACION] El tipo de cambio de compra no puede superar al de venta.', 1;
        IF LEN(@Fuente) > 60 THROW 51204, N'[ADM_VALIDACION] La fuente admite hasta 60 caracteres.', 1;
        BEGIN TRANSACTION;
        SET @Propia = 1;
        DECLARE @Anterior NVARCHAR(MAX), @Posterior NVARCHAR(MAX);
        IF @Id IS NOT NULL
        BEGIN
            SELECT @Anterior = (SELECT anterior.Fecha, anterior.Compra, anterior.Venta, anterior.Fuente FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES)
            FROM dbo.TipoCambio AS anterior WITH (UPDLOCK, HOLDLOCK)
            WHERE anterior.TipoCambioId = @Id AND anterior.VersionFila = @VersionOriginal;
            IF @Anterior IS NULL THROW 51209, N'[ADM_CONCURRENCIA] El registro cambió o ya no existe. Vuelve a consultarlo.', 1;
        END;
        IF EXISTS (SELECT 1 FROM dbo.TipoCambio AS otro WITH (UPDLOCK, HOLDLOCK) WHERE otro.Fecha = @Fecha AND (@Id IS NULL OR otro.TipoCambioId <> @Id))
            THROW 51210, N'[ADM_VALIDACION] Ya existe el tipo de cambio de esa fecha. Edítalo desde el listado.', 1;
        IF @Id IS NULL
        BEGIN
            INSERT INTO dbo.TipoCambio (Fecha, Compra, Venta, Fuente, UsuarioRegistro) VALUES (@Fecha, @Compra, @Venta, @Fuente, @UsuarioId);
            SET @Id = CONVERT(BIGINT, SCOPE_IDENTITY());
        END
        ELSE
            UPDATE dbo.TipoCambio SET Fecha = @Fecha, Compra = @Compra, Venta = @Venta, Fuente = @Fuente,
                FechaActualizacion = SYSUTCDATETIME(), UsuarioActualizacion = @UsuarioId
            WHERE TipoCambioId = @Id;
        SELECT @Posterior = (SELECT posterior.Fecha, posterior.Compra, posterior.Venta, posterior.Fuente FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES)
        FROM dbo.TipoCambio AS posterior WHERE posterior.TipoCambioId = @Id;
        DECLARE @Cambios NVARCHAR(MAX) = (SELECT JSON_QUERY(@Anterior) AS Anterior, JSON_QUERY(@Posterior) AS Nuevo FOR JSON PATH, WITHOUT_ARRAY_WRAPPER);
        DECLARE @Accion NVARCHAR(60) = CASE WHEN @Anterior IS NULL THEN N'CREAR' ELSE N'ACTUALIZAR' END;
        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @Id);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'TipoCambio', @RegistroId, @Accion, NULL, NULL, NULL, NULL, @Cambios;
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
