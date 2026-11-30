-- Firma: FRANCO LARA | Create date: 30/11/2026 | Valida y audita el ajuste del siguiente correlativo global.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_PresupuestoCorrelativoGlobal_Guardar
    @UsuarioId NVARCHAR(128),
    @CorrelacionId UNIQUEIDENTIFIER,
    @Siguiente BIGINT,
    @Motivo NVARCHAR(MAX)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @TransaccionPropia BIT = 0;
    BEGIN TRY
        IF NOT EXISTS
        (
            SELECT 1 FROM dbo.AspNetUsers AS usuario
            INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId = usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId = rol.RoleId
            WHERE usuario.Id = @UsuarioId AND usuario.Activo = 1 AND permiso.CodigoPermiso = N'CONFIGURACION.CONSULTAR'
        )
        OR NOT EXISTS
        (
            SELECT 1 FROM dbo.AspNetUserRoles AS rol
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId = rol.RoleId
            WHERE rol.UserId = @UsuarioId AND permiso.CodigoPermiso = N'CONFIGURACION.EDITAR'
        )
            THROW 51300, N'[HYT_PERMISO] No tiene permiso para ajustar el correlativo.', 1;
        IF @@TRANCOUNT <> 0
            THROW 51302, N'[HYT_VALIDACION] La operación administra su transacción.', 1;
        SET @Motivo = NULLIF(TRIM(@Motivo), N'');
        IF @Siguiente IS NULL OR @Siguiente < 1 OR @Motivo IS NULL OR DATALENGTH(@Motivo) > 2000
            THROW 51305, N'[HYT_VALIDACION] Ingresa un correlativo positivo y un motivo de hasta 1000 caracteres.', 1;

        BEGIN TRANSACTION;
        SET @TransaccionPropia = 1;
        DECLARE @Ultimo BIGINT, @MayorRegistrado BIGINT;
        SELECT @Ultimo = contador.Ultimo
        FROM dbo.PresupuestoCorrelativoGlobal AS contador WITH (UPDLOCK, HOLDLOCK)
        WHERE contador.Id = 1;
        IF @Ultimo IS NULL
            THROW 51305, N'[HYT_VALIDACION] El correlativo global de presupuestos no está inicializado.', 1;
        SELECT @MayorRegistrado = MAX(TRY_CONVERT(BIGINT, SUBSTRING(p.NumeroPresupuesto, 7, 34)))
        FROM dbo.Presupuesto AS p;
        IF @Siguiente <= @Ultimo OR @Siguiente <= @MayorRegistrado
            THROW 51305, N'[HYT_VALIDACION] El siguiente correlativo debe superar el contador global y todos los correlativos registrados. Revisa el mínimo actualizado.', 1;

        IF @Siguiente - 1 > @Ultimo
        BEGIN
            UPDATE dbo.PresupuestoCorrelativoGlobal SET Ultimo = @Siguiente - 1 WHERE Id = 1;
            DECLARE @Cambios NVARCHAR(MAX) =
            (
                SELECT @Ultimo + 1 AS SiguienteCorrelativoAnterior, @Siguiente AS SiguienteCorrelativoNuevo
                FOR JSON PATH, WITHOUT_ARRAY_WRAPPER
            );
            EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'ConfiguracionHYT', N'1',
                N'AJUSTAR_CORRELATIVO_PRESUPUESTO', NULL, NULL, NULL, @Motivo, @Cambios;
        END;
        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @TransaccionPropia = 1 AND XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
GO
GRANT EXECUTE ON OBJECT::dbo.spu_PresupuestoCorrelativoGlobal_Guardar TO hyt_app_executor;
GO
