-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Ficha del cliente con historial paginado.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_MantCliente_Obtener
    @UsuarioId NVARCHAR(128), @Id BIGINT, @PaginaAuditoria INT = 1
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'CLIENTES.CONSULTAR') = 0
            THROW 51200, N'[ADM_PERMISO] No tiene permiso para consultar clientes.', 1;
        IF @PaginaAuditoria < 1 OR @PaginaAuditoria > 100000000 THROW 51201, N'[ADM_VALIDACION] Página no válida.', 1;
        SELECT (SELECT m.ClienteId AS Id, m.Codigo, m.TipoEntidad, m.TipoIdentificacion, tipo.Abreviatura AS TipoIdentificacionLabel,
                m.NumeroIdentificacion, m.RazonSocial, m.Nombres, m.Apellidos, m.NombreComercial, m.DireccionFiscal, m.CodigoUbigeo,
                m.CorreoComprobantes, m.Telefono, m.CondicionPago, m.DiasCredito, m.AgenteRetencion, m.Activo, m.VersionFila,
                CASE WHEN m.TipoEntidad = N'NATURAL' THEN CONCAT_WS(N' ', m.Nombres, m.Apellidos) ELSE m.RazonSocial END AS Descripcion,
                m.FechaRegistro, creador.Nombres AS UsuarioRegistro, m.FechaActualizacion, editor.Nombres AS UsuarioActualizacion
            FROM dbo.Cliente AS m
            INNER JOIN dbo.CatSunatTipoDocIdentidad AS tipo ON tipo.Codigo = m.TipoIdentificacion
            INNER JOIN dbo.AspNetUsers AS creador ON creador.Id = m.UsuarioRegistro
            LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id = m.UsuarioActualizacion
            WHERE m.ClienteId = @Id FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES) AS Datos;
        SELECT evento.Accion, usuario.Nombres AS Usuario, evento.FechaRegistro, evento.EstadoAnterior, evento.EstadoNuevo, evento.CambiosJson
        FROM dbo.EventoAuditoria AS evento INNER JOIN dbo.AspNetUsers AS usuario ON usuario.Id = evento.UsuarioId
        WHERE evento.Entidad = N'Cliente' AND evento.RegistroId = CONVERT(NVARCHAR(100), @Id)
        ORDER BY evento.FechaRegistro DESC, evento.EventoId DESC
        OFFSET (CONVERT(BIGINT, @PaginaAuditoria) - 1) * 20 ROWS FETCH NEXT 20 ROWS ONLY;
        SELECT COUNT_BIG(1) AS Total FROM dbo.EventoAuditoria AS evento
        WHERE evento.Entidad = N'Cliente' AND evento.RegistroId = CONVERT(NVARCHAR(100), @Id);
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
