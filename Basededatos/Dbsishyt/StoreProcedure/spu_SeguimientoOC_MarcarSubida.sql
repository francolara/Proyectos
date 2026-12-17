-- Firma: FRANCO LARA | Create date: 10/12/2026 | Aplica y audita la fecha de subida a las OC elegidas en una sola transacción.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_SeguimientoOC_MarcarSubida
    @UsuarioId NVARCHAR(128),
    @Fecha DATE,
    @Seleccion NVARCHAR(MAX)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @Propia BIT=0;

    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,N'OC_CLIENTE.CONSULTAR')=0 OR dbo.fn_HYTPermiso(@UsuarioId,N'OC_CLIENTE.MODIFICAR')=0
            THROW 51400,N'[HYT_PERMISO] No tiene permiso para modificar la fecha de subida de OC.',1;
        IF @@TRANCOUNT<>0
            THROW 51402,N'[HYT_VALIDACION] La operación administra su transacción.',1;
        IF @Fecha IS NULL OR ISNULL(ISJSON(@Seleccion,ARRAY),0)<>1
            THROW 51407,N'[HYT_VALIDACION] Indica la fecha y selecciona las órdenes de compra.',1;

        DECLARE @Solicitadas TABLE (Id BIGINT NULL,VersionHex VARCHAR(128) NULL);
        INSERT INTO @Solicitadas (Id,VersionHex)
        SELECT opcion.Id,opcion.VersionHex
        FROM OPENJSON(@Seleccion) WITH (Id BIGINT '$.Id',VersionHex VARCHAR(128) '$.Version') AS opcion;

        DECLARE @Cantidad INT=(SELECT COUNT(1) FROM @Solicitadas);
        IF @Cantidad NOT BETWEEN 1 AND 500
            OR EXISTS(SELECT 1 FROM @Solicitadas AS opcion WHERE opcion.Id IS NULL OR opcion.Id<=0
                OR ISNULL(LEN(opcion.VersionHex),0)<>16 OR TRY_CONVERT(BINARY(8),opcion.VersionHex,2) IS NULL)
            OR @Cantidad<>(SELECT COUNT(DISTINCT opcion.Id) FROM @Solicitadas AS opcion)
            THROW 51407,N'[HYT_VALIDACION] Selecciona entre 1 y 500 órdenes de compra válidas.',1;

        DECLARE @Cambios TABLE (Id BIGINT PRIMARY KEY,FechaAnterior DATE NULL);
        BEGIN TRANSACTION;
        SET @Propia=1;

        IF EXISTS
        (
            SELECT 1
            FROM @Solicitadas AS opcion
            LEFT JOIN dbo.OrdenCompraCliente AS oc WITH (UPDLOCK,HOLDLOCK) ON oc.OrdenCompraId=opcion.Id
            WHERE oc.OrdenCompraId IS NULL OR
              (oc.FechaSubidaPlataforma IS DISTINCT FROM @Fecha AND oc.VersionFila<>CONVERT(BINARY(8),opcion.VersionHex,2))
        )
            THROW 51411,N'[HYT_CONCURRENCIA] Una orden cambió. Vuelve a abrir el listado y revisa la selección.',1;

        UPDATE oc
            SET FechaSubidaPlataforma=@Fecha, FechaActualizacion=SYSUTCDATETIME(), UsuarioActualizacion=@UsuarioId
        OUTPUT inserted.OrdenCompraId,deleted.FechaSubidaPlataforma INTO @Cambios (Id,FechaAnterior)
        FROM dbo.OrdenCompraCliente AS oc
        INNER JOIN @Solicitadas AS opcion ON opcion.Id=oc.OrdenCompraId
        WHERE oc.FechaSubidaPlataforma IS DISTINCT FROM @Fecha;

        DECLARE @Correlacion UNIQUEIDENTIFIER=NEWID(),@Id BIGINT,@Anterior DATE,@Registro NVARCHAR(100),@Detalle NVARCHAR(MAX);
        DECLARE cambios CURSOR LOCAL FAST_FORWARD FOR SELECT cambio.Id,cambio.FechaAnterior FROM @Cambios AS cambio;
        OPEN cambios;
        FETCH NEXT FROM cambios INTO @Id,@Anterior;
        WHILE @@FETCH_STATUS=0
        BEGIN
            SET @Registro=CONVERT(NVARCHAR(100),@Id);
            SET @Detalle=(SELECT @Anterior AS FechaAnterior,@Fecha AS FechaNueva FOR JSON PATH,WITHOUT_ARRAY_WRAPPER,INCLUDE_NULL_VALUES);
            EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@Correlacion,N'OrdenCompraCliente',@Registro,N'MARCAR_SUBIDA_PLATAFORMA',
                @FechaEvento=@Fecha,@CambiosJson=@Detalle;
            FETCH NEXT FROM cambios INTO @Id,@Anterior;
        END;
        CLOSE cambios;
        DEALLOCATE cambios;

        COMMIT TRANSACTION;
        SET @Propia=0;
        SELECT COUNT(1) AS Actualizadas FROM @Cambios;
    END TRY
    BEGIN CATCH
        IF @Propia=1 AND XACT_STATE()<>0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO
