-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Indica si un usuario activo tiene un permiso.
-- =============================================
CREATE OR ALTER FUNCTION dbo.fn_AdmPermiso(@UsuarioId NVARCHAR(128),@Codigo NVARCHAR(80))
RETURNS BIT
AS
BEGIN
    DECLARE @Resultado BIT=0;
    IF EXISTS(SELECT 1 FROM dbo.AspNetUsers AS usuario INNER JOIN dbo.AspNetUserRoles AS asignacion ON asignacion.UserId=usuario.Id
        INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=asignacion.RoleId
        WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND usuario.DebeCambiarClave=0 AND permiso.CodigoPermiso=@Codigo)
        SET @Resultado=1;
    RETURN @Resultado;
END;
