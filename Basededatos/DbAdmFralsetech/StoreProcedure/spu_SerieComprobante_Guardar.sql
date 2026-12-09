-- =============================================
-- Author:        FRANCO LARA
-- Create date:   05/12/2026
-- Description:   Registra una serie de comprobante (4 caracteres, F/B según tipo).
-- =============================================
CREATE OR ALTER PROCEDURE dbo.spu_SerieComprobante_Guardar
    @UsuarioId NVARCHAR(128),@Tipo VARCHAR(20),@Serie NVARCHAR(100)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRY
        IF dbo.fn_AdmPermiso(@UsuarioId,N'CONFIGURACION.CONSULTAR')=0 OR dbo.fn_AdmPermiso(@UsuarioId,N'CONFIGURACION.EDITAR')=0
            THROW 51600,N'[ADM_PERMISO] No tiene permiso para editar la configuración.',1;
        SET @Serie=UPPER(TRIM(@Serie));
        IF @Tipo IS NULL OR @Tipo NOT IN ('01','03','07') OR @Serie IS NULL OR LEN(@Serie)<>4 OR (@Tipo='01' AND LEFT(@Serie,1)<>N'F') OR (@Tipo='03' AND LEFT(@Serie,1)<>N'B') OR (@Tipo='07' AND LEFT(@Serie,1) NOT IN (N'F',N'B'))
            OR @Serie COLLATE Latin1_General_100_BIN2 LIKE N'%[^A-Z0-9]%'
            THROW 51601,N'[ADM_VALIDACION] Selecciona un tipo y escribe una serie de 4 caracteres (F para facturas, B para boletas).',1;
        BEGIN TRANSACTION;
        IF EXISTS(SELECT 1 FROM dbo.SerieComprobante WITH(UPDLOCK,HOLDLOCK) WHERE Tipo=@Tipo AND Serie=@Serie)
            THROW 51601,N'[ADM_VALIDACION] Esa serie ya existe para el tipo seleccionado.',1;
        INSERT INTO dbo.SerieComprobante(Tipo,Serie,UsuarioRegistro) VALUES(@Tipo,@Serie,@UsuarioId);
        DECLARE @Registro NVARCHAR(100)=CONCAT(@Tipo,N'-',@Serie),@Operacion UNIQUEIDENTIFIER=NEWID();
        EXEC dbo.spu_RegistrarAuditoria @UsuarioId,@Operacion,N'SerieComprobante',@Registro,N'CREAR';
        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF XACT_STATE()<>0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
