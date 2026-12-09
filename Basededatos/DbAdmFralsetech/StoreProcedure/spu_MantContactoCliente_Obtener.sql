-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Ficha del contacto con historial paginado.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_MantContactoCliente_Obtener
    @UsuarioId NVARCHAR(128), @Id BIGINT, @PaginaAuditoria INT = 1
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'CONTACTOS.CONSULTAR') = 0
            THROW 51200, N'[ADM_PERMISO] No tiene permiso para consultar contactos.', 1;
        IF @PaginaAuditoria < 1 OR @PaginaAuditoria > 100000000 THROW 51201, N'[ADM_VALIDACION] Página no válida.', 1;
        SELECT (SELECT m.ContactoId AS Id, m.ClienteId,
                CONCAT(cliente.Codigo, N' · ', CASE WHEN cliente.TipoEntidad = N'NATURAL' THEN CONCAT_WS(N' ', cliente.Nombres, cliente.Apellidos) ELSE cliente.RazonSocial END) AS ClienteIdLabel,
                m.Nombre, m.Cargo, m.Correo, m.Telefono, m.Principal, m.RecibeCotizaciones, m.RecibeComprobantes, m.Activo, m.VersionFila,
                m.FechaRegistro, creador.Nombres AS UsuarioRegistro, m.FechaActualizacion, editor.Nombres AS UsuarioActualizacion
            FROM dbo.ContactoCliente AS m
            INNER JOIN dbo.Cliente AS cliente ON cliente.ClienteId = m.ClienteId
            INNER JOIN dbo.AspNetUsers AS creador ON creador.Id = m.UsuarioRegistro
            LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id = m.UsuarioActualizacion
            WHERE m.ContactoId = @Id FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES) AS Datos;
        SELECT evento.Accion, usuario.Nombres AS Usuario, evento.FechaRegistro, evento.EstadoAnterior, evento.EstadoNuevo, evento.CambiosJson
        FROM dbo.EventoAuditoria AS evento INNER JOIN dbo.AspNetUsers AS usuario ON usuario.Id = evento.UsuarioId
        WHERE evento.Entidad = N'ContactoCliente' AND evento.RegistroId = CONVERT(NVARCHAR(100), @Id)
        ORDER BY evento.FechaRegistro DESC, evento.EventoId DESC
        OFFSET (CONVERT(BIGINT, @PaginaAuditoria) - 1) * 20 ROWS FETCH NEXT 20 ROWS ONLY;
        SELECT COUNT_BIG(1) AS Total FROM dbo.EventoAuditoria AS evento
        WHERE evento.Entidad = N'ContactoCliente' AND evento.RegistroId = CONVERT(NVARCHAR(100), @Id);
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
