-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Guarda los datos del emisor, cotización (incluye cuentas bancarias) y SUNAT con concurrencia y auditoría.
-- Modificado:    FRANCO LARA - 08/12/2026: cuentas bancarias en texto libre.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_ConfiguracionEmpresa_Guardar
    @UsuarioId NVARCHAR(128), @CorrelacionId UNIQUEIDENTIFIER, @Datos NVARCHAR(MAX), @VersionOriginal BINARY(8) = NULL
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT = 0;
    BEGIN TRY
        IF @@TRANCOUNT <> 0 THROW 51302, N'[ADM_VALIDACION] La operación administra su transacción.', 1;
        IF dbo.fn_AdmPermiso(@UsuarioId, N'CONFIGURACION.EDITAR') = 0
            THROW 51300, N'[ADM_PERMISO] No tiene permiso para editar la configuración.', 1;
        IF ISJSON(@Datos) <> 1 THROW 51303, N'[ADM_VALIDACION] Datos no válidos.', 1;
        IF EXISTS (SELECT 1 FROM OPENJSON(@Datos) AS campo INNER JOIN (VALUES (N'Ruc', 11), (N'RazonSocial', 200), (N'NombreComercial', 200),
                (N'Direccion', 300), (N'CodigoUbigeo', 6), (N'CodigoEstablecimiento', 4), (N'Telefono', 50), (N'Correo', 256), (N'Web', 200),
                (N'SubtituloCotizacion', 2000), (N'ConsideracionesCotizacion', 20000), (N'NombreFirmante', 150), (N'CargoFirmante', 150),
                (N'CuentaDetraccion', 30), (N'AmbienteSunat', 12), (N'CuentasBancarias', 1000)) AS limite(Nombre, Largo)
            ON limite.Nombre = campo.[key] COLLATE DATABASE_DEFAULT WHERE LEN(campo.value) > limite.Largo)
            THROW 51306, N'[ADM_VALIDACION] Un campo supera su longitud permitida.', 1;
        DECLARE @Ruc NVARCHAR(11) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Ruc'))), N''),
            @Razon NVARCHAR(200) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.RazonSocial'))), N''),
            @CodigoUbigeo CHAR(6) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.CodigoUbigeo'))), N''),
            @Establecimiento CHAR(4) = COALESCE(NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.CodigoEstablecimiento'))), N''), '0000'),
            @Validez SMALLINT = TRY_CONVERT(SMALLINT, JSON_VALUE(@Datos, N'$.ValidezCotizacionDias')),
            @Ambiente NVARCHAR(12) = COALESCE(NULLIF(JSON_VALUE(@Datos, N'$.AmbienteSunat'), N''), N'BETA'),
            @Cuenta NVARCHAR(30) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.CuentaDetraccion'))), N'');
        IF @Ruc IS NULL OR LEN(@Ruc) <> 11 OR @Ruc LIKE N'%[^0-9]%' OR @Razon IS NULL
            THROW 51305, N'[ADM_VALIDACION] Completa RUC de once dígitos y razón social.', 1;
        IF @CodigoUbigeo IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.UbigeoDistritos AS distrito WHERE distrito.CodigoUbigeo = @CodigoUbigeo AND distrito.Activo = 1)
            THROW 51305, N'[ADM_VALIDACION] Selecciona un ubigeo válido.', 1;
        IF LEN(@Establecimiento) <> 4 OR @Establecimiento LIKE '%[^0-9]%'
            THROW 51305, N'[ADM_VALIDACION] El código de establecimiento SUNAT tiene cuatro dígitos (0000 para el domicilio fiscal).', 1;
        IF @Validez IS NULL OR @Validez NOT BETWEEN 1 AND 365
            THROW 51305, N'[ADM_VALIDACION] La validez de la cotización debe estar entre 1 y 365 días.', 1;
        IF @Ambiente NOT IN (N'BETA', N'PRODUCCION') THROW 51305, N'[ADM_VALIDACION] Selecciona el ambiente SUNAT.', 1;
        IF @Cuenta IS NOT NULL AND @Cuenta LIKE N'%[^0-9-]%' THROW 51305, N'[ADM_VALIDACION] La cuenta de detracciones solo admite números y guiones.', 1;
        BEGIN TRANSACTION;
        SET @Propia = 1;
        DECLARE @Anterior NVARCHAR(MAX), @Nuevo NVARCHAR(MAX), @Existe BIT = 0;
        SELECT @Existe = 1, @Anterior = (SELECT empresa.Ruc, empresa.RazonSocial, empresa.NombreComercial, empresa.Direccion, empresa.CodigoUbigeo,
                empresa.CodigoEstablecimiento, empresa.Telefono, empresa.Correo, empresa.Web, empresa.SubtituloCotizacion, empresa.ConsideracionesCotizacion,
                empresa.ValidezCotizacionDias, empresa.NombreFirmante, empresa.CargoFirmante, empresa.CuentaDetraccion, empresa.AmbienteSunat, empresa.CuentasBancarias
                FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES)
        FROM dbo.ConfiguracionEmpresa AS empresa WITH (UPDLOCK, HOLDLOCK) WHERE empresa.Id = 1;
        IF @Existe = 1 AND NOT EXISTS (SELECT 1 FROM dbo.ConfiguracionEmpresa AS empresa WHERE empresa.Id = 1 AND empresa.VersionFila = @VersionOriginal)
            THROW 51309, N'[ADM_CONCURRENCIA] La configuración cambió. Vuelve a consultarla.', 1;
        IF @Existe = 0 AND @VersionOriginal IS NOT NULL THROW 51309, N'[ADM_CONCURRENCIA] La configuración ya no existe. Vuelve a consultarla.', 1;
        IF @Existe = 0 INSERT INTO dbo.ConfiguracionEmpresa (Id, Ruc, RazonSocial, UsuarioRegistro) VALUES (1, @Ruc, @Razon, @UsuarioId);
        UPDATE dbo.ConfiguracionEmpresa SET Ruc = @Ruc, RazonSocial = @Razon,
            NombreComercial = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.NombreComercial'))), N''),
            Direccion = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Direccion'))), N''), CodigoUbigeo = @CodigoUbigeo, CodigoEstablecimiento = @Establecimiento,
            Telefono = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Telefono'))), N''), Correo = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Correo'))), N''),
            Web = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Web'))), N''),
            SubtituloCotizacion = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.SubtituloCotizacion'))), N''),
            ConsideracionesCotizacion = (SELECT NULLIF(dato.value, N'') FROM OPENJSON(@Datos) AS dato WHERE dato.[key] = N'ConsideracionesCotizacion'),
            ValidezCotizacionDias = @Validez,
            NombreFirmante = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.NombreFirmante'))), N''), CargoFirmante = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.CargoFirmante'))), N''),
            CuentaDetraccion = @Cuenta, AmbienteSunat = @Ambiente,
            CuentasBancarias = (SELECT NULLIF(LTRIM(RTRIM(dato.value)), N'') FROM OPENJSON(@Datos) AS dato WHERE dato.[key] = N'CuentasBancarias'),
            FechaActualizacion = CASE WHEN @Existe = 1 THEN SYSUTCDATETIME() ELSE NULL END,
            UsuarioActualizacion = CASE WHEN @Existe = 1 THEN @UsuarioId ELSE NULL END
        WHERE Id = 1;
        SELECT @Nuevo = (SELECT empresa.Ruc, empresa.RazonSocial, empresa.NombreComercial, empresa.Direccion, empresa.CodigoUbigeo,
                empresa.CodigoEstablecimiento, empresa.Telefono, empresa.Correo, empresa.Web, empresa.SubtituloCotizacion, empresa.ConsideracionesCotizacion,
                empresa.ValidezCotizacionDias, empresa.NombreFirmante, empresa.CargoFirmante, empresa.CuentaDetraccion, empresa.AmbienteSunat, empresa.CuentasBancarias
                FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES)
        FROM dbo.ConfiguracionEmpresa AS empresa WHERE empresa.Id = 1;
        DECLARE @Cambios NVARCHAR(MAX) = (SELECT JSON_QUERY(@Anterior) AS Anterior, JSON_QUERY(@Nuevo) AS Nuevo FOR JSON PATH, WITHOUT_ARRAY_WRAPPER),
            @Accion NVARCHAR(60) = CASE WHEN @Existe = 0 THEN N'CREAR' ELSE N'ACTUALIZAR' END;
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'ConfiguracionEmpresa', N'1', @Accion, NULL, NULL, NULL, NULL, @Cambios;
        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @Propia = 1 AND XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
