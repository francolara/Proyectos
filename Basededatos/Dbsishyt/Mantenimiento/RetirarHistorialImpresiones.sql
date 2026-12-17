-- Firma: FRANCO LARA | Create date: 17/12/2026 | Retira la tabla de historial de impresiones que el script 102 conserva cuando tiene filas. Audita el retiro.
-- Selecciona la base HYT de destino después de aplicar el script 102. 0 muestra la vista previa y 1 aplica con un usuario activo de HYT.
SET NOCOUNT ON;
SET XACT_ABORT ON;

DECLARE @Aplicar BIT = 0;
DECLARE @UsuarioId NVARCHAR(128) = NULL;
DECLARE @CorrelacionId UNIQUEIDENTIFIER = NEWID();

IF @@TRANCOUNT <> 0
    THROW 51920, N'Ejecuta el retiro fuera de una transacción existente.', 1;

IF OBJECT_ID(N'dbo.Presupuesto', N'U') IS NULL OR COL_LENGTH(N'dbo.Presupuesto', N'FechaEliminacion') IS NULL
    THROW 51921, N'Selecciona la base de SistemaWebHYT y aplica antes el script 102.', 1;

IF OBJECT_ID(N'dbo.ImpresionPresupuesto', N'U') IS NULL
BEGIN
    SELECT N'La tabla dbo.ImpresionPresupuesto ya no existe. No hay nada que retirar.' AS Resultado;
    RETURN;
END;

BEGIN TRY
    IF @Aplicar = 1 AND NOT EXISTS (
        SELECT 1 FROM dbo.AspNetUsers AS usuario
        WHERE usuario.Id = @UsuarioId AND usuario.Activo = 1
    )
        THROW 51922, N'Indica el Id de un usuario activo de HYT para la auditoría.', 1;

    IF EXISTS (
        SELECT 1 FROM sys.foreign_keys AS referencia
        WHERE referencia.referenced_object_id = OBJECT_ID(N'dbo.ImpresionPresupuesto')
    )
        THROW 51923, N'Otra tabla referencia dbo.ImpresionPresupuesto. Revisa la referencia antes de retirarla.', 1;

    IF EXISTS (
        SELECT 1 FROM sys.sql_expression_dependencies AS dependencia
        INNER JOIN sys.objects AS objeto ON objeto.object_id = dependencia.referencing_id
        WHERE dependencia.referenced_id = OBJECT_ID(N'dbo.ImpresionPresupuesto')
            AND objeto.object_id <> OBJECT_ID(N'dbo.ImpresionPresupuesto')
            AND objeto.parent_object_id <> OBJECT_ID(N'dbo.ImpresionPresupuesto')
    )
        THROW 51924, N'Un procedimiento, función o vista usa dbo.ImpresionPresupuesto. Aplica antes la actualización completa.', 1;

    BEGIN TRANSACTION;

    DECLARE @Filas BIGINT, @Primera DATETIME2(3), @Ultima DATETIME2(3);
    EXEC sys.sp_executesql
        N'SELECT @Filas = COUNT_BIG(1), @Primera = MIN(impresion.FechaRegistro), @Ultima = MAX(impresion.FechaRegistro)
          FROM dbo.ImpresionPresupuesto AS impresion WITH (TABLOCKX, HOLDLOCK);',
        N'@Filas BIGINT OUTPUT, @Primera DATETIME2(3) OUTPUT, @Ultima DATETIME2(3) OUTPUT',
        @Filas = @Filas OUTPUT, @Primera = @Primera OUTPUT, @Ultima = @Ultima OUTPUT;

    SELECT CASE WHEN @Aplicar = 1 THEN N'Retirada' ELSE N'Vista previa' END AS Accion,
        @Filas AS Filas, @Primera AS PrimeraImpresionUTC, @Ultima AS UltimaImpresionUTC;

    IF @Aplicar = 1
    BEGIN
        DROP TABLE dbo.ImpresionPresupuesto;

        DECLARE @Cambios NVARCHAR(MAX) = (
            SELECT @Filas AS FilasRetiradas, @Primera AS PrimeraImpresionUTC, @Ultima AS UltimaImpresionUTC
            FOR JSON PATH, WITHOUT_ARRAY_WRAPPER
        );
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'ImpresionPresupuesto', N'TABLA',
            N'RETIRAR_HISTORIAL_IMPRESIONES', NULL, NULL, NULL,
            N'Historial de impresiones sin uso desde la impresión bajo demanda.', @Cambios;

        COMMIT TRANSACTION;
    END
    ELSE
        ROLLBACK TRANSACTION;
END TRY
BEGIN CATCH
    IF XACT_STATE() <> 0 ROLLBACK TRANSACTION;
    DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
    SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
    RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
END CATCH;
