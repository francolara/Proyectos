-- Firma: FRANCO LARA | Create date: 02/12/2026 | Convierte la posicion del maestro de materiales a entero.
USE [SistemaWebHYT];
GO
SET NOCOUNT ON;
SET XACT_ABORT ON;

IF EXISTS
(
    SELECT 1 FROM sys.columns AS columna
    WHERE columna.object_id = OBJECT_ID(N'dbo.ServicioMaterial')
      AND columna.name = N'Posicion' AND columna.system_type_id <> TYPE_ID(N'int')
)
BEGIN
    BEGIN TRY
        BEGIN TRANSACTION;
        IF EXISTS
        (
            SELECT 1 FROM dbo.ServicioMaterial WITH (TABLOCKX, HOLDLOCK)
            WHERE NULLIF(TRIM(CONVERT(NVARCHAR(60), Posicion)), N'') IS NOT NULL
              AND TRY_CONVERT(INT, Posicion) IS NULL
        )
            THROW 51204, N'Hay posiciones que no son enteros. Corrige esos valores antes de migrar.', 1;

        UPDATE dbo.ServicioMaterial
        SET Posicion = NULL
        WHERE Posicion IS NOT NULL AND TRIM(CONVERT(NVARCHAR(60), Posicion)) = N'';

        ALTER TABLE dbo.ServicioMaterial ALTER COLUMN Posicion INT NULL;
        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000), @ErrorSeverity INT, @ErrorState INT;
        SELECT @ErrorMessage = ERROR_MESSAGE(), @ErrorSeverity = ERROR_SEVERITY(), @ErrorState = ERROR_STATE();
        RAISERROR (@ErrorMessage, @ErrorSeverity, @ErrorState);
    END CATCH;
END;
GO
