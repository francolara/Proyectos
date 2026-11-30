-- Firma: FRANCO LARA | Create date: 30/11/2026 | Consulta el mínimo permitido para el próximo correlativo.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_PresupuestoCorrelativoGlobal_Obtener
    @UsuarioId NVARCHAR(128)
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF NOT EXISTS
        (
            SELECT 1 FROM dbo.AspNetUsers AS usuario
            INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId = usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId = rol.RoleId
            WHERE usuario.Id = @UsuarioId AND usuario.Activo = 1 AND permiso.CodigoPermiso = N'CONFIGURACION.CONSULTAR'
        )
            THROW 51300, N'[HYT_PERMISO] No tiene permiso para consultar el correlativo.', 1;
        DECLARE @Ultimo BIGINT, @MayorRegistrado BIGINT;
        SELECT @Ultimo = contador.Ultimo FROM dbo.PresupuestoCorrelativoGlobal AS contador WHERE contador.Id = 1;
        IF @Ultimo IS NULL
            THROW 51305, N'[HYT_VALIDACION] El correlativo global de presupuestos no está inicializado.', 1;
        SELECT @MayorRegistrado = MAX(TRY_CONVERT(BIGINT, SUBSTRING(p.NumeroPresupuesto, 7, 34)))
        FROM dbo.Presupuesto AS p;
        SELECT CASE WHEN @MayorRegistrado > @Ultimo THEN @MayorRegistrado ELSE @Ultimo END AS Ultimo;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
GO
GRANT EXECUTE ON OBJECT::dbo.spu_PresupuestoCorrelativoGlobal_Obtener TO hyt_app_executor;
GO
