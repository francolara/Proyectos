-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Modificado:    FRANCO LARA - 08/12/2026: devuelve CuentasBancarias.
-- Description:   Datos del emisor, cotización y SUNAT con historial paginado.
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_ConfiguracionEmpresa_Obtener
    @UsuarioId NVARCHAR(128), @Pagina INT = 1
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId, N'CONFIGURACION.CONSULTAR') = 0
            THROW 51300, N'[ADM_PERMISO] No tiene permiso para consultar la configuración.', 1;
        IF @Pagina < 1 OR @Pagina > 100000000 THROW 51301, N'[ADM_VALIDACION] Página no válida.', 1;
        SELECT (SELECT empresa.Id, empresa.Ruc, empresa.RazonSocial, empresa.NombreComercial, empresa.Direccion, empresa.CodigoUbigeo,
                empresa.CodigoEstablecimiento, empresa.Telefono, empresa.Correo, empresa.Web, empresa.SubtituloCotizacion,
                empresa.ConsideracionesCotizacion, empresa.ValidezCotizacionDias, empresa.NombreFirmante, empresa.CargoFirmante,
                empresa.FirmaDocumentoJson, empresa.CuentaDetraccion, empresa.AmbienteSunat, empresa.CuentasBancarias,
                empresa.FechaRegistro, creador.Nombres AS UsuarioRegistro, empresa.FechaActualizacion, editor.Nombres AS UsuarioActualizacion, empresa.VersionFila
            FROM dbo.ConfiguracionEmpresa AS empresa
            INNER JOIN dbo.AspNetUsers AS creador ON creador.Id = empresa.UsuarioRegistro
            LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id = empresa.UsuarioActualizacion
            WHERE empresa.Id = 1
            FOR JSON PATH, WITHOUT_ARRAY_WRAPPER, INCLUDE_NULL_VALUES) AS Datos;
        SELECT evento.Accion, usuario.Nombres AS Usuario, evento.FechaRegistro, evento.EstadoAnterior, evento.EstadoNuevo, evento.CambiosJson
        FROM dbo.EventoAuditoria AS evento INNER JOIN dbo.AspNetUsers AS usuario ON usuario.Id = evento.UsuarioId
        WHERE evento.Entidad = N'ConfiguracionEmpresa' AND evento.RegistroId = N'1'
        ORDER BY evento.EventoId DESC OFFSET (CONVERT(BIGINT, @Pagina) - 1) * 20 ROWS FETCH NEXT 20 ROWS ONLY;
        SELECT COUNT_BIG(1) AS Total FROM dbo.EventoAuditoria AS evento WHERE evento.Entidad = N'ConfiguracionEmpresa' AND evento.RegistroId = N'1';
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
