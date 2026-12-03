-- Firma: FRANCO LARA | Create date: 02/12/2026 | Aplica en una transaccion cobros individuales y masivos.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_ComprobanteHYT_CobranzaGuardar
    @UsuarioId NVARCHAR(128), @OperacionId UNIQUEIDENTIFIER, @Fecha DATE,
    @Medio VARCHAR(20), @Referencia NVARCHAR(100), @Datos NVARCHAR(MAX)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,N'COBRANZA.CONSULTAR')=0 OR dbo.fn_HYTPermiso(@UsuarioId,N'COBRANZA.EDITAR')=0
            THROW 51600,N'[HYT_PERMISO] No tiene permiso para registrar cobros.',1;
        SET @Referencia=NULLIF(TRIM(@Referencia),N'');
        IF @OperacionId IS NULL OR @OperacionId='00000000-0000-0000-0000-000000000000' OR @Fecha IS NULL
           OR @Fecha>CONVERT(DATE,SYSUTCDATETIME() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time')
           OR @Medio IS NULL OR @Medio NOT IN ('TRANSFERENCIA','DEPOSITO','CHEQUE','EFECTIVO','OTRO')
           OR @Referencia IS NULL OR COALESCE(ISJSON(@Datos),0)<>1 OR LEFT(LTRIM(@Datos),1)<>'['
            THROW 51601,N'[HYT_VALIDACION] Completa la fecha, el medio y el número de operación.',1;
        DECLARE @Aplicaciones TABLE (ComprobanteId BIGINT NULL, Importe DECIMAL(38,10) NULL);
        INSERT @Aplicaciones(ComprobanteId,Importe)
        SELECT TRY_CONVERT(BIGINT,fila.Id), TRY_CONVERT(DECIMAL(38,10),fila.Importe)
        FROM OPENJSON(@Datos) WITH (Id NVARCHAR(30) '$.ComprobanteId', Importe NVARCHAR(60) '$.Importe') AS fila;
        IF (SELECT COUNT(1) FROM @Aplicaciones) NOT BETWEEN 1 AND 100
           OR EXISTS(SELECT 1 FROM @Aplicaciones AS a WHERE a.ComprobanteId IS NULL OR a.ComprobanteId<=0
               OR a.Importe IS NULL OR a.Importe<=0 OR a.Importe<>ROUND(a.Importe,2) OR TRY_CONVERT(DECIMAL(18,2),a.Importe) IS NULL)
           OR EXISTS(SELECT 1 FROM @Aplicaciones AS a GROUP BY a.ComprobanteId HAVING COUNT(1)>1)
            THROW 51601,N'[HYT_VALIDACION] Revisa la selección y los importes. Usa hasta dos decimales por factura.',1;
        DECLARE @Seleccion NVARCHAR(MAX)=(SELECT a.ComprobanteId,CONVERT(DECIMAL(18,2),a.Importe) AS Importe
            FROM @Aplicaciones AS a ORDER BY a.ComprobanteId FOR JSON PATH);
        DECLARE @Huella VARBINARY(32)=HASHBYTES('SHA2_256',
            (SELECT @Fecha AS Fecha,@Medio AS Medio,@Referencia AS Referencia,JSON_QUERY(@Seleccion) AS Facturas FOR JSON PATH,WITHOUT_ARRAY_WRAPPER));
        BEGIN TRANSACTION;
        DECLARE @Id BIGINT, @Cliente BIGINT, @Moneda NVARCHAR(3), @Cantidad INT;
        SELECT @Id=op.CobranzaId FROM dbo.CobranzaOperacionHYT AS op WITH(UPDLOCK,HOLDLOCK) WHERE op.OperacionId=@OperacionId;
        IF @Id IS NOT NULL
        BEGIN
            IF NOT EXISTS(SELECT 1 FROM dbo.CobranzaOperacionHYT AS op WHERE op.CobranzaId=@Id AND op.Huella=@Huella AND op.UsuarioRegistro=@UsuarioId)
                THROW 51601,N'[HYT_VALIDACION] La solicitud ya se usó con otros datos.',1;
            COMMIT TRANSACTION;
            SELECT @Id;
            RETURN;
        END;
        SELECT @Cliente=MIN(c.ClienteId), @Moneda=MIN(c.Moneda), @Cantidad=COUNT(1)
        FROM @Aplicaciones AS a INNER JOIN dbo.ComprobanteHYT AS c WITH(UPDLOCK,HOLDLOCK) ON c.ComprobanteId=a.ComprobanteId;
        IF @Cantidad<>(SELECT COUNT(1) FROM @Aplicaciones) OR @Cliente IS NULL OR EXISTS
        (
            SELECT 1 FROM @Aplicaciones AS a
            INNER JOIN dbo.ComprobanteHYT AS c ON c.ComprobanteId=a.ComprobanteId
            OUTER APPLY dbo.fn_ComprobanteHYT_SaldoVenta(c.ComprobanteId) AS venta
            WHERE c.EsVenta=0 OR c.Tipo<>'01' OR NULLIF(c.Serie,N'') IS NULL OR NULLIF(c.Numero,N'') IS NULL
                OR c.EstadoSunat IN ('RECHAZADO','ANULADO','BAJA')
                OR c.ClienteId<>@Cliente OR c.Moneda<>@Moneda OR c.Fecha>@Fecha
                OR venta.LoteId IS NOT NULL OR a.Importe>COALESCE(venta.SaldoPendiente,0)
        )
            THROW 51601,N'[HYT_VALIDACION] Revisa los saldos, la fecha y que las facturas sean del mismo cliente y moneda, sin factoring.',1;
        IF EXISTS(SELECT 1 FROM dbo.CobranzaOperacionHYT AS op WITH(UPDLOCK,HOLDLOCK)
            WHERE op.ClienteId=@Cliente AND op.Moneda=@Moneda AND op.Fecha=@Fecha AND op.Medio=@Medio AND op.Referencia=@Referencia)
            THROW 51601,N'[HYT_VALIDACION] El número de operación ya se registró para ese cliente, fecha, moneda y medio.',1;
        INSERT dbo.CobranzaOperacionHYT(OperacionId,Huella,ClienteId,Moneda,Fecha,Medio,Referencia,UsuarioRegistro)
        VALUES(@OperacionId,@Huella,@Cliente,@Moneda,@Fecha,@Medio,@Referencia,@UsuarioId);
        SET @Id=SCOPE_IDENTITY();
        INSERT dbo.CobranzaAplicacionHYT(CobranzaId,ComprobanteId,Importe)
        SELECT @Id,a.ComprobanteId,CONVERT(DECIMAL(18,2),a.Importe) FROM @Aplicaciones AS a;
        DECLARE @Registro NVARCHAR(100)=CONVERT(NVARCHAR(100),@Id);
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@OperacionId,N'CobranzaOperacionHYT',@Registro,N'REGISTRAR',@CambiosJson=@Seleccion;
        COMMIT TRANSACTION;
        SELECT @Id;
    END TRY
    BEGIN CATCH
        IF XACT_STATE()<>0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO
GRANT EXECUTE ON OBJECT::dbo.spu_ComprobanteHYT_CobranzaGuardar TO hyt_app_executor;
GO