-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Ficha del producto o servicio con historial paginado.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_MantProductoServicio_Obtener
    @UsuarioId NVARCHAR(128), @Id BIGINT, @PaginaAuditoria INT = 1
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'PRODUCTOS.CONSULTAR') = 0
            THROW 51200, N'[ADM_PERMISO] No tiene permiso para consultar productos y servicios.', 1;
        IF @PaginaAuditoria < 1 OR @PaginaAuditoria > 100000000 THROW 51201, N'[ADM_VALIDACION] Página no válida.', 1;
        SELECT (SELECT m.ProductoId AS Id, m.Codigo, m.Tipo, m.Descripcion, m.DescripcionLarga, m.UnidadMedida, m.AfectacionIGV,
                m.PrecioReferencial, m.Moneda, m.PrecioIncluyeIGV, m.Modalidad, m.AfectoDetraccion, m.CodigoDetraccion,
                detraccion.Porcentaje AS PorcentajeDetraccion, m.Activo, m.VersionFila,
                m.FechaRegistro, creador.Nombres AS UsuarioRegistro, m.FechaActualizacion, editor.Nombres AS UsuarioActualizacion
            FROM dbo.ProductoServicio AS m
            INNER JOIN dbo.AspNetUsers AS creador ON creador.Id = m.UsuarioRegistro
            LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id = m.UsuarioActualizacion
            LEFT JOIN dbo.CatSunatDetraccion AS detraccion ON detraccion.Codigo = m.CodigoDetraccion
            WHERE m.ProductoId = @Id FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES) AS Datos;
        SELECT evento.Accion, usuario.Nombres AS Usuario, evento.FechaRegistro, evento.EstadoAnterior, evento.EstadoNuevo, evento.CambiosJson
        FROM dbo.EventoAuditoria AS evento INNER JOIN dbo.AspNetUsers AS usuario ON usuario.Id = evento.UsuarioId
        WHERE evento.Entidad = N'ProductoServicio' AND evento.RegistroId = CONVERT(NVARCHAR(100), @Id)
        ORDER BY evento.FechaRegistro DESC, evento.EventoId DESC
        OFFSET (CONVERT(BIGINT, @PaginaAuditoria) - 1) * 20 ROWS FETCH NEXT 20 ROWS ONLY;
        SELECT COUNT_BIG(1) AS Total FROM dbo.EventoAuditoria AS evento
        WHERE evento.Entidad = N'ProductoServicio' AND evento.RegistroId = CONVERT(NVARCHAR(100), @Id);
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
