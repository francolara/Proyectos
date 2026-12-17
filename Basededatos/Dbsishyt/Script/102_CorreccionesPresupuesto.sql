-- Firma: FRANCO LARA | Create date: 17/12/2026 | Habilita correcciones, baja lógica y unicidad de números vigentes. Retira el historial de impresiones.
USE [SistemaWebHYT];
GO
SET NOCOUNT ON;
SET XACT_ABORT ON;
SET QUOTED_IDENTIFIER ON;
SET ANSI_NULLS ON;
GO
IF COL_LENGTH(N'dbo.Presupuesto',N'FechaEliminacion') IS NULL
    ALTER TABLE dbo.Presupuesto ADD FechaEliminacion DATETIME2(3) NULL;
GO
BEGIN TRY
    BEGIN TRANSACTION;
    IF NOT EXISTS (SELECT 1 FROM sys.indexes AS i WHERE i.object_id=OBJECT_ID(N'dbo.Presupuesto')
        AND i.name=N'UX_Presupuesto_NumeroPresupuesto' AND i.has_filter=1)
    BEGIN
        DROP INDEX IF EXISTS UX_Presupuesto_NumeroPresupuesto ON dbo.Presupuesto;
        CREATE UNIQUE INDEX UX_Presupuesto_NumeroPresupuesto ON dbo.Presupuesto(NumeroPresupuesto)
            WHERE FechaEliminacion IS NULL;
    END;

    DECLARE @Nuevos TABLE (Codigo NVARCHAR(100));
    INSERT INTO dbo.Permiso (Codigo,Descripcion)
    OUTPUT inserted.Codigo INTO @Nuevos(Codigo)
    SELECT permiso.Codigo,permiso.Descripcion
    FROM (VALUES (N'PRESUPUESTOS.CAMBIAR_TIPO',N'Cambiar tipo de atención de un presupuesto registrado'),
                 (N'PRESUPUESTOS.ELIMINAR',N'Eliminar un presupuesto registrado')) AS permiso(Codigo,Descripcion)
    WHERE NOT EXISTS (SELECT 1 FROM dbo.Permiso AS actual WHERE actual.Codigo=permiso.Codigo);

    INSERT INTO dbo.RolPermiso (RoleId,CodigoPermiso)
    SELECT rol.Id,nuevo.Codigo FROM dbo.AspNetRoles AS rol CROSS JOIN @Nuevos AS nuevo
    WHERE rol.NormalizedName=N'ADMINISTRADOR';

    DROP PROCEDURE IF EXISTS dbo.spu_Presupuesto_ObtenerImpresion;
    DROP PROCEDURE IF EXISTS dbo.spu_Presupuesto_ListarImpresiones;
    -- Una base con copias históricas requiere una purga autorizada por separado.
    IF OBJECT_ID(N'dbo.ImpresionPresupuesto',N'U') IS NOT NULL
        EXEC sys.sp_executesql N'IF NOT EXISTS (SELECT 1 FROM dbo.ImpresionPresupuesto WITH (TABLOCKX,HOLDLOCK)) DROP TABLE dbo.ImpresionPresupuesto;';
    COMMIT TRANSACTION;
END TRY
BEGIN CATCH
    IF XACT_STATE()<>0 ROLLBACK TRANSACTION;
    DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
    SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
    RAISERROR (@ErrorMessage,@ErrorSeverity,@ErrorState);
END CATCH;
GO
