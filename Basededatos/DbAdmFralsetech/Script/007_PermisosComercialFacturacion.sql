-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Permisos de productos y servicios, cotizaciones y comprobantes, y su asignación a los perfiles iniciales.
--                Idempotente: solo agrega lo que falta y no quita ajustes del administrador.
-- =============================================
SET NOCOUNT ON;
SET XACT_ABORT ON;
BEGIN TRANSACTION;

MERGE dbo.Permiso AS destino
USING (VALUES
    (N'PRODUCTOS.CONSULTAR', N'Consultar productos y servicios'), (N'PRODUCTOS.CREAR', N'Registrar productos y servicios'),
    (N'PRODUCTOS.MODIFICAR', N'Editar productos y servicios'), (N'PRODUCTOS.ACTIVAR', N'Activar o desactivar productos y servicios'),
    (N'COTIZACIONES.CONSULTAR', N'Consultar cotizaciones'), (N'COTIZACIONES.CREAR', N'Registrar cotizaciones'),
    (N'COTIZACIONES.MODIFICAR', N'Editar cotizaciones y crear versiones'), (N'COTIZACIONES.ESTADO', N'Cambiar el estado de cotizaciones'),
    (N'COTIZACIONES.IMPRIMIR', N'Imprimir cotizaciones'),
    (N'COMPROBANTES.CONSULTAR', N'Consultar comprobantes'), (N'COMPROBANTES.CREAR', N'Registrar comprobantes en borrador'),
    (N'COMPROBANTES.MODIFICAR', N'Editar comprobantes en borrador'), (N'COMPROBANTES.EMITIR', N'Emitir y enviar comprobantes a SUNAT'),
    (N'COMPROBANTES.ANULAR', N'Anular comprobantes (baja y resumen)'), (N'COMPROBANTES.IMPRIMIR', N'Imprimir y descargar comprobantes'))
    AS origen (Codigo, Descripcion)
ON destino.Codigo = origen.Codigo
WHEN MATCHED THEN UPDATE SET Descripcion = origen.Descripcion
WHEN NOT MATCHED THEN INSERT (Codigo, Descripcion) VALUES (origen.Codigo, origen.Descripcion);

DECLARE @Asignacion TABLE (RoleId NVARCHAR(128), CodigoPermiso NVARCHAR(80));
INSERT INTO @Asignacion (RoleId, CodigoPermiso)
SELECT N'ADM-ADMIN', permiso.Codigo FROM dbo.Permiso AS permiso
WHERE permiso.Codigo LIKE N'PRODUCTOS.%' OR permiso.Codigo LIKE N'COTIZACIONES.%' OR permiso.Codigo LIKE N'COMPROBANTES.%'
UNION ALL
SELECT N'ADM-COMERCIAL', permiso.Codigo FROM dbo.Permiso AS permiso
WHERE permiso.Codigo LIKE N'PRODUCTOS.%' OR permiso.Codigo LIKE N'COTIZACIONES.%' OR permiso.Codigo = N'COMPROBANTES.CONSULTAR'
UNION ALL
SELECT N'ADM-FACTURACION', permiso.Codigo FROM dbo.Permiso AS permiso
WHERE permiso.Codigo LIKE N'COMPROBANTES.%' OR permiso.Codigo IN (N'PRODUCTOS.CONSULTAR', N'COTIZACIONES.CONSULTAR', N'COTIZACIONES.IMPRIMIR')
UNION ALL
SELECT N'ADM-CONSULTA', permiso.Codigo FROM dbo.Permiso AS permiso
WHERE permiso.Codigo IN (N'PRODUCTOS.CONSULTAR', N'COTIZACIONES.CONSULTAR', N'COTIZACIONES.IMPRIMIR', N'COMPROBANTES.CONSULTAR', N'COMPROBANTES.IMPRIMIR');

INSERT INTO dbo.RolPermiso (RoleId, CodigoPermiso)
SELECT asignacion.RoleId, asignacion.CodigoPermiso FROM @Asignacion AS asignacion
WHERE EXISTS (SELECT 1 FROM dbo.AspNetRoles AS rol WHERE rol.Id = asignacion.RoleId)
    AND NOT EXISTS (SELECT 1 FROM dbo.RolPermiso AS asignado WHERE asignado.RoleId = asignacion.RoleId AND asignado.CodigoPermiso = asignacion.CodigoPermiso);

COMMIT TRANSACTION;
