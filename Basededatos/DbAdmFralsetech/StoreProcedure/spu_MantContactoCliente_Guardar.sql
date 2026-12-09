-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Crea o edita un contacto; un único contacto principal activo por cliente.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_MantContactoCliente_Guardar
    @UsuarioId NVARCHAR(128), @CorrelacionId UNIQUEIDENTIFIER, @Datos NVARCHAR(MAX),
    @Id BIGINT = NULL, @VersionOriginal BINARY(8) = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT = 0;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, CASE WHEN @Id IS NULL THEN N'CONTACTOS.CREAR' ELSE N'CONTACTOS.MODIFICAR' END) = 0
            THROW 51700, N'[ADM_PERMISO] No tiene permiso para esta acción.', 1;
        IF @@TRANCOUNT <> 0 THROW 51202, N'[ADM_VALIDACION] La operación administra su transacción.', 1;
        IF ISJSON(@Datos) <> 1 THROW 51203, N'[ADM_VALIDACION] Datos no válidos.', 1;
        IF EXISTS (SELECT 1 FROM OPENJSON(@Datos) AS campo INNER JOIN (VALUES (N'Nombre', 150), (N'Cargo', 100), (N'Correo', 256), (N'Telefono', 50)) AS limite(Nombre, Largo)
            ON limite.Nombre = campo.[key] COLLATE DATABASE_DEFAULT WHERE LEN(campo.value) > limite.Largo)
            THROW 51204, N'[ADM_VALIDACION] Un campo supera su longitud permitida.', 1;
        DECLARE @ClienteId BIGINT = TRY_CONVERT(BIGINT, JSON_VALUE(@Datos, N'$.ClienteId')),
            @Nombre NVARCHAR(150) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Nombre'))), N''),
            @Cargo NVARCHAR(100) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Cargo'))), N''),
            @Correo NVARCHAR(256) = LOWER(NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Correo'))), N'')),
            @Telefono NVARCHAR(50) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Telefono'))), N''),
            @Principal BIT = COALESCE(TRY_CONVERT(BIT, JSON_VALUE(@Datos, N'$.Principal')), 0),
            @RecibeCotizaciones BIT = COALESCE(TRY_CONVERT(BIT, JSON_VALUE(@Datos, N'$.RecibeCotizaciones')), 0),
            @RecibeComprobantes BIT = COALESCE(TRY_CONVERT(BIT, JSON_VALUE(@Datos, N'$.RecibeComprobantes')), 0),
            @Activo BIT = TRY_CONVERT(BIT, JSON_VALUE(@Datos, N'$.Activo'));
        IF @ClienteId IS NULL OR NOT EXISTS (SELECT 1 FROM dbo.Cliente AS cliente WHERE cliente.ClienteId = @ClienteId)
            THROW 51205, N'[ADM_VALIDACION] Selecciona el cliente.', 1;
        IF @Nombre IS NULL THROW 51205, N'[ADM_VALIDACION] Completa el nombre del contacto.', 1;
        IF @Activo IS NULL THROW 51205, N'[ADM_VALIDACION] Indica si el contacto está activo.', 1;
        IF @Correo IS NOT NULL AND @Correo NOT LIKE N'%_@_%._%' THROW 51204, N'[ADM_VALIDACION] Ingresa un correo válido.', 1;
        IF (@RecibeCotizaciones = 1 OR @RecibeComprobantes = 1) AND @Correo IS NULL
            THROW 51204, N'[ADM_VALIDACION] Registra un correo para enviar cotizaciones o comprobantes.', 1;
        IF @Activo = 0 SET @Principal = 0;
        BEGIN TRANSACTION;
        SET @Propia = 1;
        DECLARE @Anterior NVARCHAR(MAX), @Posterior NVARCHAR(MAX);
        IF @Id IS NOT NULL
        BEGIN
            SELECT @Anterior = (SELECT anterior.ClienteId, anterior.Nombre, anterior.Cargo, anterior.Correo, anterior.Telefono, anterior.Principal,
                    anterior.RecibeCotizaciones, anterior.RecibeComprobantes, anterior.Activo FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES)
            FROM dbo.ContactoCliente AS anterior WITH (UPDLOCK, HOLDLOCK)
            WHERE anterior.ContactoId = @Id AND anterior.VersionFila = @VersionOriginal;
            IF @Anterior IS NULL THROW 51209, N'[ADM_CONCURRENCIA] El registro cambió o ya no existe. Vuelve a consultarlo.', 1;
            IF TRY_CONVERT(BIGINT, JSON_VALUE(@Anterior, N'$.ClienteId')) <> @ClienteId THROW 51205, N'[ADM_VALIDACION] El contacto no puede cambiar de cliente.', 1;
            IF @Activo <> TRY_CONVERT(BIT, JSON_VALUE(@Anterior, N'$.Activo')) AND dbo.fn_AdmPermiso(@UsuarioId, N'CONTACTOS.ACTIVAR') = 0
                THROW 51700, N'[ADM_PERMISO] No tiene permiso para activar o desactivar contactos.', 1;
        END;
        IF @Principal = 1
            UPDATE dbo.ContactoCliente SET Principal = 0, FechaActualizacion = SYSUTCDATETIME(), UsuarioActualizacion = @UsuarioId
            WHERE ClienteId = @ClienteId AND Principal = 1 AND (@Id IS NULL OR ContactoId <> @Id);
        IF @Id IS NULL
        BEGIN
            INSERT INTO dbo.ContactoCliente (ClienteId, Nombre, Cargo, Correo, Telefono, Principal, RecibeCotizaciones, RecibeComprobantes, Activo, UsuarioRegistro)
            VALUES (@ClienteId, @Nombre, @Cargo, @Correo, @Telefono, @Principal, @RecibeCotizaciones, @RecibeComprobantes, @Activo, @UsuarioId);
            SET @Id = CONVERT(BIGINT, SCOPE_IDENTITY());
        END
        ELSE
            UPDATE dbo.ContactoCliente SET Nombre = @Nombre, Cargo = @Cargo, Correo = @Correo, Telefono = @Telefono, Principal = @Principal,
                RecibeCotizaciones = @RecibeCotizaciones, RecibeComprobantes = @RecibeComprobantes, Activo = @Activo,
                FechaActualizacion = SYSUTCDATETIME(), UsuarioActualizacion = @UsuarioId
            WHERE ContactoId = @Id;
        SELECT @Posterior = (SELECT posterior.ClienteId, posterior.Nombre, posterior.Cargo, posterior.Correo, posterior.Telefono, posterior.Principal,
                posterior.RecibeCotizaciones, posterior.RecibeComprobantes, posterior.Activo FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES)
        FROM dbo.ContactoCliente AS posterior WHERE posterior.ContactoId = @Id;
        DECLARE @EstadoAnterior NVARCHAR(40) = JSON_VALUE(@Anterior, N'$.Activo'), @EstadoNuevo NVARCHAR(40) = JSON_VALUE(@Posterior, N'$.Activo');
        DECLARE @Cambios NVARCHAR(MAX) = (SELECT JSON_QUERY(@Anterior) AS Anterior, JSON_QUERY(@Posterior) AS Nuevo FOR JSON PATH, WITHOUT_ARRAY_WRAPPER);
        DECLARE @Accion NVARCHAR(60) = CASE WHEN @Anterior IS NULL THEN N'CREAR' WHEN COALESCE(@EstadoAnterior, N'') <> COALESCE(@EstadoNuevo, N'') THEN N'CAMBIAR_ESTADO' ELSE N'ACTUALIZAR' END;
        DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @Id);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'ContactoCliente', @RegistroId, @Accion, @EstadoAnterior, @EstadoNuevo, NULL, NULL, @Cambios;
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
