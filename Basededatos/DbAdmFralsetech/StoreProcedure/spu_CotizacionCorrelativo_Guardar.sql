-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Ajusta formato y siguiente número de cotización, con motivo y auditoría.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_CotizacionCorrelativo_Guardar
    @UsuarioId NVARCHAR(128), @CorrelacionId UNIQUEIDENTIFIER, @Datos NVARCHAR(MAX), @VersionOriginal BINARY(8)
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
        DECLARE @Prefijo NVARCHAR(10) = UPPER(NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Prefijo'))), N'')),
            @IncluyeAnio BIT = TRY_CONVERT(BIT, JSON_VALUE(@Datos, N'$.IncluyeAnio')),
            @ReiniciaAnual BIT = TRY_CONVERT(BIT, JSON_VALUE(@Datos, N'$.ReiniciaAnual')),
            @Digitos TINYINT = TRY_CONVERT(TINYINT, JSON_VALUE(@Datos, N'$.Digitos')),
            @Siguiente BIGINT = TRY_CONVERT(BIGINT, JSON_VALUE(@Datos, N'$.Siguiente')),
            @Motivo NVARCHAR(1000) = NULLIF(LTRIM(RTRIM(JSON_VALUE(@Datos, N'$.Motivo'))), N'');
        IF @Prefijo IS NULL OR LEN(@Prefijo) > 10 OR @Prefijo COLLATE Latin1_General_100_BIN2 LIKE N'%[^A-Z0-9]%'
            THROW 51305, N'[ADM_VALIDACION] El prefijo admite hasta 10 letras o números.', 1;
        IF @IncluyeAnio IS NULL OR @ReiniciaAnual IS NULL OR @Digitos IS NULL OR @Digitos NOT BETWEEN 3 AND 8
            THROW 51305, N'[ADM_VALIDACION] Revisa el formato del correlativo (entre 3 y 8 dígitos).', 1;
        IF @Siguiente IS NULL OR @Siguiente < 1 OR LEN(CONVERT(NVARCHAR(20), @Siguiente)) > @Digitos
            THROW 51305, N'[ADM_VALIDACION] El siguiente número debe ser positivo y caber en los dígitos configurados.', 1;
        IF @Motivo IS NULL THROW 51305, N'[ADM_VALIDACION] Escribe el motivo del ajuste.', 1;
        BEGIN TRANSACTION;
        SET @Propia = 1;
        DECLARE @Anterior NVARCHAR(MAX);
        SELECT @Anterior = (SELECT correlativo.Prefijo, correlativo.IncluyeAnio, correlativo.ReiniciaAnual, correlativo.Digitos, correlativo.Anio,
                correlativo.Ultimo + 1 AS Siguiente FOR JSON PATH, WITHOUT_ARRAY_WRAPPER)
        FROM dbo.CotizacionCorrelativo AS correlativo WITH (UPDLOCK, HOLDLOCK)
        WHERE correlativo.Id = 1 AND correlativo.VersionFila = @VersionOriginal;
        IF @Anterior IS NULL THROW 51309, N'[ADM_CONCURRENCIA] El correlativo cambió. Vuelve a consultarlo.', 1;
        UPDATE dbo.CotizacionCorrelativo SET Prefijo = @Prefijo, IncluyeAnio = @IncluyeAnio, ReiniciaAnual = @ReiniciaAnual, Digitos = @Digitos,
            Anio = YEAR(SYSDATETIME()), Ultimo = @Siguiente - 1, FechaActualizacion = SYSUTCDATETIME(), UsuarioActualizacion = @UsuarioId
        WHERE Id = 1;
        DECLARE @Nuevo NVARCHAR(MAX) = (SELECT @Prefijo AS Prefijo, @IncluyeAnio AS IncluyeAnio, @ReiniciaAnual AS ReiniciaAnual,
                @Digitos AS Digitos, YEAR(SYSDATETIME()) AS Anio, @Siguiente AS Siguiente FOR JSON PATH, WITHOUT_ARRAY_WRAPPER);
        DECLARE @Cambios NVARCHAR(MAX) = (SELECT JSON_QUERY(@Anterior) AS Anterior, JSON_QUERY(@Nuevo) AS Nuevo FOR JSON PATH, WITHOUT_ARRAY_WRAPPER);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'CotizacionCorrelativo', N'1', N'AJUSTAR_CORRELATIVO', NULL, NULL, NULL, @Motivo, @Cambios;
        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @Propia = 1 AND XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
