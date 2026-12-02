-- Firma: FRANCO LARA | Create date: 02/12/2026 | Consulta o ajusta el contador de la serie seleccionada.
-- Firma: FRANCO LARA | Create date: 30/11/2026 | Consulta el mínimo permitido para el próximo correlativo.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_PresupuestoCorrelativoGlobal_Obtener
    @UsuarioId NVARCHAR(128),
    @TipoAtencion NVARCHAR(20)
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
        IF @TipoAtencion IS NULL OR @TipoAtencion NOT IN (N'EMERGENCIA', N'INVITACION')
            THROW 51305, N'[HYT_VALIDACION] Selecciona una serie de presupuesto válida.', 1;
        DECLARE @Ultimo BIGINT;
        SELECT @Ultimo = contador.Ultimo FROM dbo.PresupuestoCorrelativoSerie AS contador WHERE contador.TipoAtencion = @TipoAtencion;
        IF @Ultimo IS NULL
            THROW 51305, N'[HYT_VALIDACION] El correlativo de este tipo no está inicializado.', 1;
        SELECT @Ultimo AS Ultimo;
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
