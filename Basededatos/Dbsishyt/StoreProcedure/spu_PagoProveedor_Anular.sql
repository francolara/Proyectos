-- Firma: FRANCO LARA | Create date: 02/12/2026 | Anula un abono y registra el motivo en auditoría, con el bloqueo del costo.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_PagoProveedor_Anular
    @UsuarioId NVARCHAR(128),
    @CostoProveedorId BIGINT,
    @PagoProveedorId BIGINT,
    @Motivo NVARCHAR(1000)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId, N'PAGOS_PROVEEDOR.CONSULTAR') = 0
           OR dbo.fn_HYTPermiso(@UsuarioId, N'PAGOS_PROVEEDOR.EDITAR') = 0
            THROW 51000, N'No tiene permiso para anular pagos a proveedores.', 1;

        SET @Motivo = NULLIF(TRIM(@Motivo), N'');
        IF @Motivo IS NULL OR LEN(@Motivo) > 300
            THROW 51000, N'Indique un motivo de anulación de hasta 300 caracteres.', 1;

        BEGIN TRANSACTION;
        DECLARE @Costo DECIMAL(18,2);
        SELECT @Costo = costo.Importe
        FROM dbo.CostoProveedorPresupuesto AS costo WITH (UPDLOCK, HOLDLOCK)
        WHERE costo.CostoProveedorId = @CostoProveedorId;
        IF @Costo IS NULL OR NOT EXISTS (
            SELECT 1 FROM dbo.PagoProveedorHYT AS pago
            WHERE pago.PagoProveedorId = @PagoProveedorId AND pago.CostoProveedorId = @CostoProveedorId)
            THROW 51000, N'El abono no pertenece a este costo.', 1;

        UPDATE dbo.PagoProveedorHYT
        SET FechaAnulacion = SYSUTCDATETIME(), MotivoAnulacion = @Motivo
        WHERE PagoProveedorId = @PagoProveedorId AND CostoProveedorId = @CostoProveedorId AND FechaAnulacion IS NULL;

        IF @@ROWCOUNT = 1
        BEGIN
            DECLARE @RegistroId NVARCHAR(100) = CONVERT(NVARCHAR(100), @PagoProveedorId);
            DECLARE @CorrelacionId UNIQUEIDENTIFIER = NEWID();
            EXEC dbo.spu_RegistrarAuditoria @UsuarioId, @CorrelacionId, N'PagoProveedorHYT', @RegistroId,
                N'ANULAR', @EstadoAnterior = N'REGISTRADO', @EstadoNuevo = N'ANULADO', @Motivo = @Motivo;
        END;
        COMMIT TRANSACTION;
        SELECT @PagoProveedorId AS PagoProveedorId;
    END TRY
    BEGIN CATCH
        IF XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH
END;
GO
GRANT EXECUTE ON OBJECT::dbo.spu_PagoProveedor_Anular TO hyt_app_executor;
GO
