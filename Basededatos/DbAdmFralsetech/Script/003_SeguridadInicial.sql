-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Permisos, perfiles iniciales y asignación de permisos. Idempotente.
-- =============================================
SET NOCOUNT ON;
SET XACT_ABORT ON;
BEGIN TRANSACTION;

MERGE dbo.Permiso AS destino
USING (VALUES
    (N'CLIENTES.CONSULTAR', N'Consultar clientes'), (N'CLIENTES.CREAR', N'Registrar clientes'),
    (N'CLIENTES.MODIFICAR', N'Editar clientes'), (N'CLIENTES.ACTIVAR', N'Activar o desactivar clientes'),
    (N'CONTACTOS.CONSULTAR', N'Consultar contactos de clientes'), (N'CONTACTOS.CREAR', N'Registrar contactos de clientes'),
    (N'CONTACTOS.MODIFICAR', N'Editar contactos de clientes'), (N'CONTACTOS.ACTIVAR', N'Activar o desactivar contactos'),
    (N'TIPO_CAMBIO.CONSULTAR', N'Consultar tipo de cambio'), (N'TIPO_CAMBIO.CREAR', N'Registrar tipo de cambio'),
    (N'TIPO_CAMBIO.MODIFICAR', N'Corregir tipo de cambio'),
    (N'REPORTES.IMPRIMIR', N'Imprimir listados'),
    (N'CONFIGURACION.CONSULTAR', N'Consultar configuración'), (N'CONFIGURACION.EDITAR', N'Editar configuración'),
    (N'USUARIOS.CONSULTAR', N'Consultar usuarios'), (N'USUARIOS.CREAR', N'Registrar usuarios'),
    (N'USUARIOS.MODIFICAR', N'Editar usuarios'), (N'USUARIOS.ACTIVAR', N'Activar o desactivar usuarios'),
    (N'USUARIOS.RESTABLECER', N'Restablecer contraseña de usuarios'),
    (N'PERFILES.CONSULTAR', N'Consultar perfiles de acceso'), (N'PERFILES.EDITAR', N'Crear y editar perfiles de acceso'),
    (N'AUDITORIA.CONSULTAR', N'Consultar auditoría'))
    AS origen (Codigo, Descripcion)
ON destino.Codigo = origen.Codigo
WHEN MATCHED THEN UPDATE SET Descripcion = origen.Descripcion
WHEN NOT MATCHED THEN INSERT (Codigo, Descripcion) VALUES (origen.Codigo, origen.Descripcion);

MERGE dbo.AspNetRoles AS destino
USING (VALUES (N'ADM-ADMIN', N'Administrador'), (N'ADM-COMERCIAL', N'Comercial'),
    (N'ADM-FACTURACION', N'Facturación'), (N'ADM-CONSULTA', N'Consulta'))
    AS origen (Id, Nombre)
ON destino.Id = origen.Id
WHEN NOT MATCHED THEN INSERT (Id, Name, NormalizedName, ConcurrencyStamp) VALUES (origen.Id, origen.Nombre, UPPER(origen.Nombre), CONVERT(NVARCHAR(36), NEWID()));

-- Administrador: todos los permisos.
INSERT INTO dbo.RolPermiso (RoleId, CodigoPermiso)
SELECT N'ADM-ADMIN', permiso.Codigo FROM dbo.Permiso AS permiso
WHERE NOT EXISTS (SELECT 1 FROM dbo.RolPermiso AS asignado WHERE asignado.RoleId = N'ADM-ADMIN' AND asignado.CodigoPermiso = permiso.Codigo);

-- Perfiles iniciales (solo se cargan si el perfil aún no tiene permisos, para no pisar ajustes del administrador).
DECLARE @Inicial TABLE (RoleId NVARCHAR(128), CodigoPermiso NVARCHAR(80));
INSERT INTO @Inicial (RoleId, CodigoPermiso)
SELECT N'ADM-COMERCIAL', permiso.Codigo FROM dbo.Permiso AS permiso
WHERE permiso.Codigo LIKE N'CLIENTES.%' OR permiso.Codigo LIKE N'CONTACTOS.%' OR permiso.Codigo IN (N'TIPO_CAMBIO.CONSULTAR', N'REPORTES.IMPRIMIR')
UNION ALL
SELECT N'ADM-FACTURACION', permiso.Codigo FROM dbo.Permiso AS permiso
WHERE permiso.Codigo LIKE N'TIPO_CAMBIO.%' OR permiso.Codigo IN (N'CLIENTES.CONSULTAR', N'CONTACTOS.CONSULTAR', N'REPORTES.IMPRIMIR')
UNION ALL
SELECT N'ADM-CONSULTA', permiso.Codigo FROM dbo.Permiso AS permiso
WHERE permiso.Codigo IN (N'CLIENTES.CONSULTAR', N'CONTACTOS.CONSULTAR', N'TIPO_CAMBIO.CONSULTAR', N'REPORTES.IMPRIMIR');

INSERT INTO dbo.RolPermiso (RoleId, CodigoPermiso)
SELECT inicial.RoleId, inicial.CodigoPermiso FROM @Inicial AS inicial
WHERE NOT EXISTS (SELECT 1 FROM dbo.RolPermiso AS asignado WHERE asignado.RoleId = inicial.RoleId);

COMMIT TRANSACTION;
