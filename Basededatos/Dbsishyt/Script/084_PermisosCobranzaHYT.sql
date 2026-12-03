-- Firma: FRANCO LARA | Create date: 02/12/2026 | Otorga permisos iniciales de cobranza a Administracion.
USE [SistemaWebHYT];
GO
SET NOCOUNT ON;
INSERT INTO dbo.Permiso(Codigo,Descripcion)
SELECT nuevo.Codigo,nuevo.Descripcion
FROM (VALUES (N'COBRANZA.CONSULTAR',N'Consultar cobranzas de facturas'),
             (N'COBRANZA.EDITAR',N'Registrar cobros de facturas')) AS nuevo(Codigo,Descripcion)
WHERE NOT EXISTS(SELECT 1 FROM dbo.Permiso AS permiso WHERE permiso.Codigo=nuevo.Codigo);

INSERT INTO dbo.RolPermiso(RoleId,CodigoPermiso)
SELECT rol.Id,permiso.Codigo FROM dbo.AspNetRoles AS rol CROSS JOIN dbo.Permiso AS permiso
WHERE rol.Id IN(N'HYT-ADMIN',N'HYT-ADMINISTRACION') AND permiso.Codigo IN(N'COBRANZA.CONSULTAR',N'COBRANZA.EDITAR')
    AND NOT EXISTS(SELECT 1 FROM dbo.RolPermiso AS asignado WHERE asignado.RoleId=rol.Id AND asignado.CodigoPermiso=permiso.Codigo);
GO