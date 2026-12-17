-- Firma: FRANCO LARA | Create date: 12/12/2026 | Devuelve el FICO junto al nombre de tienda del presupuesto.
-- Firma: FRANCO LARA | Create date: 10/12/2026 | Filtra por cliente y tienda y expone la fecha y el indicador filtrable de subida a plataforma. Devuelve el subtotal sin IGV de la revisión de presupuesto vinculada como Importe.
-- Firma: FRANCO LARA | Create date: 08/12/2026 | Lista la posicion y usa el total de la revision vinculada.
-- Firma: FRANCO LARA | Create date: 02/12/2026 | Filtra y cuenta los cuatro estados según documentos vigentes. Expone la ejecución compartida y la disponibilidad de guía para las acciones.
-- Firma: FRANCO LARA | Create date: 17/11/2026 | Usa la referencia vigente para el listado de OC, su comprobante y sus pendientes.
-- Firma: FRANCO LARA | Create date: 10/11/2026 | Integra comprobantes emitidos y sus OC facturadas.
-- =============================================
-- Author:        FRANCO LARA
-- Create date:   03/11/2026
-- Description:   Lista Orden de Compra - Cliente por fecha/búsqueda, adjuntos y confirmación; veinte por página.
-- =============================================
-- Firma: FRANCO LARA | Create date: 05/11/2026 | Filtros cliente y tienda conservados desde dashboard.
-- Firma: FRANCO LARA | Create date: 06/11/2026 | Numeración visible del presupuesto por año/mes de registro en Lima y correlativo mensual; incluye número de Guía y cantidad de adjuntos según permiso GUIAS.CONSULTAR. KPI globales por estado y filtros de confirmación/facturación pendientes.
-- Firma: FRANCO LARA | Create date: 11/11/2026 | Agrega fecha de recepción y comprobante emitido para el reporte del listado.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_SeguimientoOC_Listar
    @UsuarioId NVARCHAR(128),@Desde DATETIME2(3),@HastaExclusiva DATETIME2(3),@Pagina INT=1,@Busqueda NVARCHAR(200)=NULL,@Estado NVARCHAR(40)=NULL,@Confirmada BIT=NULL,@Cliente NVARCHAR(200)=NULL,@Tienda NVARCHAR(200)=NULL,@PendienteConfirmacion BIT=0,@PendienteFacturar BIT=0,
    @ClienteId BIGINT=NULL,@TiendaId BIGINT=NULL,@PendienteSubida BIT=0
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF NOT EXISTS (SELECT 1 FROM dbo.AspNetUsers AS usuario INNER JOIN dbo.AspNetUserRoles AS rol ON rol.UserId=usuario.Id
            INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId
            WHERE usuario.Id=@UsuarioId AND usuario.Activo=1 AND permiso.CodigoPermiso=N'OC_CLIENTE.CONSULTAR')
            THROW 51400,N'[HYT_PERMISO] No tiene permiso para esta operación documental.',1;
        IF @PendienteFacturar=1 AND NOT EXISTS(SELECT 1 FROM dbo.AspNetUserRoles AS rol INNER JOIN dbo.RolPermiso AS permiso ON permiso.RoleId=rol.RoleId WHERE rol.UserId=@UsuarioId AND permiso.CodigoPermiso=N'FACTURADO.CONSULTAR')
            THROW 51400,N'[HYT_PERMISO] No tiene permiso para consultar facturación pendiente.',1;
        IF @Pagina<1 OR @Pagina>100000000 OR @Desde IS NULL OR @HastaExclusiva IS NULL OR @HastaExclusiva<=@Desde THROW 51420,N'[HYT_VALIDACION] Revisa rango de fechas y página.',1;
        SET @Busqueda=NULLIF(LTRIM(RTRIM(@Busqueda)),N'');
        DECLARE @Patron NVARCHAR(410)=N'%' + REPLACE(REPLACE(REPLACE(REPLACE(@Busqueda,N'~',N'~~'),N'%',N'~%'),N'_',N'~_'),N'[',N'~[') + N'%';
        SELECT documento.OrdenCompraId AS Id,documento.PresupuestoId AS PadreId,p.PresupuestoId,p.NumeroPresupuesto AS PresupuestoNumero,p.TipoAtencion,fuente.ClienteNombre,fuente.TiendaNombre,tienda.CentroSAPFICO AS TiendaCentroSAPFICO,
            CONVERT(NVARCHAR(100),documento.NumeroRegistroInterno) AS NumeroInterno,documento.NumeroOCCliente AS NumeroDocumento,documento.Posicion,flujo.Estado,documento.FechaEmisionOC AS FechaDocumento,documento.FechaRecepcionOC,documento.FechaSubidaPlataforma,
            fuente.CodigoMoneda,fuente.Subtotal AS Importe,
            emitido.ComprobanteId,emitido.NumeroComprobante,
            documento.FechaRegistro,creador.Nombres AS UsuarioRegistro,documento.FechaActualizacion,editor.Nombres AS UsuarioActualizacion,CONVERT(BINARY(8),documento.VersionFila) AS VersionFila,
            CONVERT(BINARY(8),p.VersionFila) AS VersionPadre,(SELECT COUNT_BIG(1) FROM dbo.OrdenCompraArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId AND archivo.Retirado=0 WHERE vinculo.OrdenCompraId=documento.OrdenCompraId) AS Adjuntos,(SELECT MIN(archivo.ArchivoId) FROM dbo.OrdenCompraArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId AND archivo.Retirado=0 WHERE vinculo.OrdenCompraId=documento.OrdenCompraId) AS PrimerArchivoId,
            ejecucion.EjecucionId,
            guiaActual.GuiaVigente,subida.PendienteSubida,
            guia.GuiaId,guia.NumeroActa AS NumeroGuia,
            (SELECT COUNT_BIG(1) FROM dbo.GuiaArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId AND archivo.Retirado=0 WHERE vinculo.GuiaId=guia.GuiaId) AS AdjuntosGuia,
            confirmacion.ConfirmacionId,confirmacion.NumeroConfirmacion,confirmacion.FechaConfirmacion,
            (SELECT COUNT_BIG(1) FROM dbo.ConfirmacionArchivo AS vinculo INNER JOIN dbo.ArchivoAdjunto AS archivo ON archivo.ArchivoId=vinculo.ArchivoId AND archivo.Retirado=0 WHERE vinculo.ConfirmacionId=confirmacion.ConfirmacionId) AS AdjuntosConfirmacion,(SELECT referencia.FechaDocumento,referencia.CodigoTipoDocumento,referencia.Serie,referencia.NumeroDocumento,referencia.FechaRegistro,autor.Nombres AS UsuarioRegistro FROM dbo.ReferenciaComprobanteExterno AS referencia INNER JOIN dbo.AspNetUsers AS autor ON autor.Id=referencia.UsuarioRegistro WHERE referencia.OrdenCompraId=documento.OrdenCompraId AND referencia.Vigente=1 AND EXISTS(SELECT 1 FROM dbo.AspNetUserRoles AS rol INNER JOIN dbo.RolPermiso AS permisoFactura ON permisoFactura.RoleId=rol.RoleId WHERE rol.UserId=@UsuarioId AND permisoFactura.CodigoPermiso=N'FACTURADO.CONSULTAR') FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES) AS Facturado
        INTO #Pagina FROM dbo.OrdenCompraCliente AS documento
        INNER JOIN dbo.Presupuesto AS p ON p.PresupuestoId=documento.PresupuestoId INNER JOIN dbo.PresupuestoRevision AS fuente ON fuente.RevisionId=documento.RevisionId LEFT JOIN dbo.ConfirmacionFacturacion AS confirmacion ON confirmacion.OrdenCompraId=documento.OrdenCompraId AND confirmacion.Vigente=1
        LEFT JOIN dbo.Ejecucion AS ejecucion ON ejecucion.PresupuestoId=p.PresupuestoId
        LEFT JOIN dbo.ReferenciaComprobanteExterno AS vigente ON vigente.OrdenCompraId=documento.OrdenCompraId AND vigente.Vigente=1
        CROSS APPLY dbo.fn_OrdenCompraCliente_Estado(documento.Estado,ejecucion.Estado,ejecucion.FechaTerminoReal,confirmacion.ConfirmacionId,vigente.ReferenciaId) AS flujo
        CROSS APPLY (VALUES(CONVERT(BIT,CASE WHEN EXISTS(
            SELECT 1 FROM dbo.GuiaConformidad AS g WHERE g.PresupuestoId=p.PresupuestoId AND g.Estado<>N'ANULADA'
        ) THEN 1 ELSE 0 END))) AS guiaActual(GuiaVigente)
        CROSS APPLY (VALUES(CONVERT(BIT,CASE
            WHEN flujo.Estado=N'EJECUTADO' AND guiaActual.GuiaVigente=1 AND documento.FechaSubidaPlataforma IS NULL
            THEN 1 ELSE 0 END))) AS subida(PendienteSubida)
        OUTER APPLY
        (
            SELECT referencia.ComprobanteId,CONCAT(referencia.Serie,N'-',referencia.NumeroDocumento) AS NumeroComprobante
            FROM dbo.ReferenciaComprobanteExterno AS referencia
            WHERE referencia.OrdenCompraId=documento.OrdenCompraId AND referencia.Vigente=1
                AND referencia.ComprobanteId IS NOT NULL AND dbo.fn_HYTPermiso(@UsuarioId,N'FACTURADO.CONSULTAR')=1
        ) AS emitido
        LEFT JOIN dbo.GuiaConformidad AS guia ON guia.PresupuestoId=p.PresupuestoId AND EXISTS
            (SELECT 1 FROM dbo.AspNetUserRoles AS rolGuia INNER JOIN dbo.RolPermiso AS permisoGuia ON permisoGuia.RoleId=rolGuia.RoleId WHERE rolGuia.UserId=@UsuarioId AND permisoGuia.CodigoPermiso=N'GUIAS.CONSULTAR')
        LEFT JOIN dbo.Tienda AS tienda ON tienda.TiendaId=p.TiendaId
        INNER JOIN dbo.AspNetUsers AS creador ON creador.Id=documento.UsuarioRegistro
        LEFT JOIN dbo.AspNetUsers AS editor ON editor.Id=documento.UsuarioActualizacion
        WHERE documento.FechaRegistro>=@Desde AND documento.FechaRegistro<@HastaExclusiva
            AND (@ClienteId IS NULL OR p.ClienteId=@ClienteId) AND (@TiendaId IS NULL OR p.TiendaId=@TiendaId)
            AND (@Cliente IS NULL OR fuente.ClienteNombre LIKE N'%'+@Cliente+N'%') AND (@Tienda IS NULL OR fuente.TiendaNombre LIKE N'%'+@Tienda+N'%')
            AND (@Busqueda IS NULL OR CONVERT(NVARCHAR(100),documento.NumeroRegistroInterno) LIKE @Patron ESCAPE N'~' OR documento.NumeroOCCliente LIKE @Patron ESCAPE N'~' OR documento.Posicion LIKE @Patron ESCAPE N'~' OR p.NumeroPresupuesto LIKE @Patron ESCAPE N'~' OR fuente.ClienteNombre LIKE @Patron ESCAPE N'~' OR fuente.TiendaNombre LIKE @Patron ESCAPE N'~')
            AND (@Confirmada IS NULL OR (@Confirmada=1 AND confirmacion.ConfirmacionId IS NOT NULL) OR (@Confirmada=0 AND confirmacion.ConfirmacionId IS NULL))
            AND (@PendienteSubida=0 OR subida.PendienteSubida=1)
            AND (@PendienteConfirmacion=0 OR confirmacion.ConfirmacionId IS NULL)
            AND (@PendienteFacturar=0 OR (vigente.ReferenciaId IS NULL AND documento.Estado<>N'CANCELADA'));
        SELECT (SELECT pagina.Id,pagina.PadreId,pagina.PresupuestoId,pagina.PresupuestoNumero,pagina.TipoAtencion,pagina.ClienteNombre,pagina.TiendaNombre,pagina.TiendaCentroSAPFICO,pagina.NumeroInterno,pagina.NumeroDocumento,pagina.Posicion,
            pagina.Estado,pagina.FechaDocumento,pagina.CodigoMoneda,pagina.Importe,pagina.FechaRegistro,pagina.UsuarioRegistro,pagina.FechaActualizacion,pagina.UsuarioActualizacion,pagina.VersionFila,pagina.VersionPadre,pagina.Adjuntos,pagina.PrimerArchivoId,
            pagina.EjecucionId,pagina.GuiaVigente,pagina.GuiaId,pagina.NumeroGuia,pagina.AdjuntosGuia,pagina.ConfirmacionId,pagina.NumeroConfirmacion,pagina.FechaConfirmacion,pagina.AdjuntosConfirmacion,pagina.ComprobanteId,pagina.NumeroComprobante,pagina.FechaRecepcionOC,pagina.FechaSubidaPlataforma,pagina.PendienteSubida,JSON_QUERY(pagina.Facturado) AS Facturado
            FROM #Pagina AS pagina WHERE (@Estado IS NULL OR pagina.Estado=@Estado) ORDER BY pagina.FechaRegistro DESC,pagina.Id DESC OFFSET (CONVERT(BIGINT,@Pagina)-1)*20 ROWS FETCH NEXT 20 ROWS ONLY FOR JSON PATH,INCLUDE_NULL_VALUES) AS Datos;
        SELECT COUNT_BIG(1) AS Total FROM #Pagina AS pagina WHERE (@Estado IS NULL OR pagina.Estado=@Estado);
        SELECT pagina.Estado,COUNT_BIG(1) AS Cantidad FROM #Pagina AS pagina GROUP BY pagina.Estado;
        DROP TABLE #Pagina;
    END TRY
    BEGIN CATCH
        IF OBJECT_ID(N'tempdb..#Pagina') IS NOT NULL DROP TABLE #Pagina;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO
