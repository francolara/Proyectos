-- Firma: FRANCO LARA | Create date: 02/12/2026 | Consulta facturas, estados, medios e historial de cobranza.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_ComprobanteHYT_CobranzaConsultar
    @UsuarioId NVARCHAR(128), @Id BIGINT=NULL, @Seleccion NVARCHAR(MAX)=NULL,
    @Desde DATE=NULL, @Hasta DATE=NULL, @Busqueda NVARCHAR(150)=NULL,
    @Estado VARCHAR(15)=NULL, @Medio VARCHAR(20)=NULL, @Pagina INT=1, @CobranzaId BIGINT=NULL
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,N'COBRANZA.CONSULTAR')=0
            THROW 51600,N'[HYT_PERMISO] No tiene permiso para consultar cobranza.',1;
        IF @Pagina NOT BETWEEN 1 AND 100000 OR @Desde>@Hasta
            OR @Estado NOT IN ('PENDIENTE','CANCELADA','ANULADA')
            OR @Medio NOT IN ('TRANSFERENCIA','DEPOSITO','CHEQUE','EFECTIVO','OTRO','FACTORING')
            THROW 51601,N'[HYT_VALIDACION] Revisa los filtros de cobranza.',1;

        DECLARE @Elegidas TABLE (Id BIGINT PRIMARY KEY);
        IF @Seleccion IS NOT NULL
            INSERT @Elegidas(Id)
            SELECT DISTINCT TRY_CONVERT(BIGINT,entrada.value) FROM OPENJSON(@Seleccion) AS entrada
            WHERE TRY_CONVERT(BIGINT,entrada.value)>0;

        SELECT c.ComprobanteId,COALESCE(NULLIF(CONCAT(c.Serie,'-',c.Numero),'-'),CONCAT('Registro ',c.ComprobanteId)) AS Factura,
               c.ClienteId,c.NombreTercero AS Cliente,c.DocumentoTercero,c.Fecha,c.FechaVencimiento,c.Moneda,c.Importe,
               c.DetraccionDocumento,venta.ImporteAplicado AS NotaCreditoAplicada,
               venta.CobradoDirecto,venta.AplicadoFactoring,venta.CobradoDirecto+venta.AplicadoFactoring AS Cobrado,
               CASE WHEN calculo.Estado='ANULADA' THEN 0 ELSE venta.SaldoPendiente END AS Saldo,
               calculo.Estado, CASE WHEN venta.EstadoFactoring='CERRADO' AND venta.Medios>0 THEN 'MIXTO'
                    WHEN venta.EstadoFactoring='CERRADO' THEN 'FACTORING' WHEN venta.Medios>1 THEN 'MIXTO'
                    ELSE venta.MedioUnico END AS Medio,
               venta.EstadoFactoring,venta.LoteId,
               CONVERT(BIT,CASE WHEN calculo.Estado='PENDIENTE' AND venta.LoteId IS NULL
                    AND NULLIF(c.Serie,N'') IS NOT NULL AND NULLIF(c.Numero,N'') IS NOT NULL THEN 1 ELSE 0 END) AS PuedeCobrar
        INTO #Facturas
        FROM dbo.ComprobanteHYT AS c
        CROSS APPLY dbo.fn_ComprobanteHYT_SaldoVenta(c.ComprobanteId) AS venta
        CROSS APPLY (VALUES (CASE WHEN c.EstadoSunat IN ('RECHAZADO','ANULADO','BAJA') THEN 'ANULADA'
                       WHEN venta.SaldoPendiente=0 THEN 'CANCELADA' ELSE 'PENDIENTE' END)) AS calculo(Estado)
        WHERE c.EsVenta=1 AND c.Tipo='01' AND NULLIF(c.Serie,N'') IS NOT NULL AND NULLIF(c.Numero,N'') IS NOT NULL
          AND (@Id IS NULL OR c.ComprobanteId=@Id)
          AND (@CobranzaId IS NULL OR EXISTS(SELECT 1 FROM dbo.CobranzaAplicacionHYT AS d
              WHERE d.CobranzaId=@CobranzaId AND d.ComprobanteId=c.ComprobanteId))
          AND (@Seleccion IS NULL OR EXISTS(SELECT 1 FROM @Elegidas AS elegido WHERE elegido.Id=c.ComprobanteId))
          AND (@Desde IS NULL OR c.Fecha>=@Desde) AND (@Hasta IS NULL OR c.Fecha<=@Hasta)
          AND (@Busqueda IS NULL OR CHARINDEX(@Busqueda,c.NombreTercero)>0 OR CHARINDEX(@Busqueda,c.DocumentoTercero)>0
               OR CHARINDEX(@Busqueda,CONCAT(c.Serie,'-',c.Numero))>0)
          AND (@Estado IS NULL OR calculo.Estado=@Estado)
          AND (@Medio IS NULL OR (@Medio='FACTORING' AND venta.EstadoFactoring='CERRADO') OR EXISTS
              (SELECT 1 FROM dbo.CobranzaAplicacionHYT AS aplicacion
               INNER JOIN dbo.CobranzaOperacionHYT AS operacion ON operacion.CobranzaId=aplicacion.CobranzaId
               WHERE aplicacion.ComprobanteId=c.ComprobanteId AND operacion.Medio=@Medio));

        SELECT (
            SELECT (SELECT COUNT_BIG(1) FROM #Facturas) AS Total,
                JSON_QUERY(COALESCE((
                    SELECT f.ComprobanteId,f.Factura,f.ClienteId,f.Cliente,f.DocumentoTercero,f.Fecha,f.FechaVencimiento,f.Moneda,
                        f.Importe,f.DetraccionDocumento,f.NotaCreditoAplicada,f.CobradoDirecto,f.AplicadoFactoring,
                        f.Cobrado,f.Saldo,f.Estado,f.Medio,f.EstadoFactoring,f.LoteId,f.PuedeCobrar
                    FROM #Facturas AS f ORDER BY f.Fecha DESC,f.ComprobanteId DESC
                    OFFSET CASE WHEN @Id IS NOT NULL OR @Seleccion IS NOT NULL OR @CobranzaId IS NOT NULL
                        THEN 0 ELSE (CONVERT(BIGINT,@Pagina)-1)*20 END ROWS
                    FETCH NEXT CASE WHEN @Seleccion IS NOT NULL OR @CobranzaId IS NOT NULL THEN 100 ELSE 20 END ROWS ONLY
                    FOR JSON PATH),N'[]')) AS Facturas,
                JSON_QUERY(COALESCE((SELECT operacion.CobranzaId,operacion.Fecha,operacion.Medio,operacion.Referencia,
                     aplicacion.Importe,usuario.Nombres AS Usuario
                     FROM dbo.CobranzaAplicacionHYT AS aplicacion
                     INNER JOIN dbo.CobranzaOperacionHYT AS operacion ON operacion.CobranzaId=aplicacion.CobranzaId
                     INNER JOIN dbo.AspNetUsers AS usuario ON usuario.Id=operacion.UsuarioRegistro
                     WHERE aplicacion.ComprobanteId=@Id ORDER BY operacion.Fecha DESC,operacion.CobranzaId DESC FOR JSON PATH),N'[]')) AS Movimientos,
                JSON_QUERY((SELECT lote.LoteId,lote.Financiera,lote.Estado,lote.FechaDesembolso,lote.Referencia,lote.ImporteDesembolsado
                     FROM #Facturas AS f INNER JOIN dbo.FactoringLoteHYT AS lote ON lote.LoteId=f.LoteId
                     WHERE f.ComprobanteId=@Id FOR JSON PATH,WITHOUT_ARRAY_WRAPPER)) AS Factoring,
                JSON_QUERY((SELECT op.CobranzaId,op.Fecha,op.Medio,op.Referencia,op.Moneda,usuario.Nombres AS Usuario,
                     JSON_QUERY((SELECT f.ComprobanteId,f.Factura,f.Cliente,d.Importe
                         FROM dbo.CobranzaAplicacionHYT AS d INNER JOIN #Facturas AS f ON f.ComprobanteId=d.ComprobanteId
                         WHERE d.CobranzaId=@CobranzaId ORDER BY f.Factura,f.ComprobanteId FOR JSON PATH)) AS Aplicaciones
                     FROM dbo.CobranzaOperacionHYT AS op
                     INNER JOIN dbo.AspNetUsers AS usuario ON usuario.Id=op.UsuarioRegistro
                     WHERE op.CobranzaId=@CobranzaId FOR JSON PATH,WITHOUT_ARRAY_WRAPPER)) AS Operacion
            FOR JSON PATH,WITHOUT_ARRAY_WRAPPER
        );
        DROP TABLE #Facturas;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO
GRANT EXECUTE ON OBJECT::dbo.spu_ComprobanteHYT_CobranzaConsultar TO hyt_app_executor;
GO