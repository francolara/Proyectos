-- Firma: FRANCO LARA | Create date: 24/11/2026 | Guarda los aportes individuales y las entidades de una planificacion mensual en una transaccion.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_PlanPensionHYT_Guardar
    @UsuarioId NVARCHAR(128), @Mes DATE, @Filas NVARCHAR(MAX)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,N'OBLIGACIONES.CONSULTAR')=0
            OR dbo.fn_HYTPermiso(@UsuarioId,N'OBLIGACIONES.EDITAR')=0
            THROW 51000,N'No tiene permiso para guardar esta planificacion.',1;
        IF @Mes IS NULL OR DAY(@Mes)<>1 OR COALESCE(ISJSON(@Filas,ARRAY),0)<>1
            THROW 51000,N'Revise el mes y las entidades de la planificacion.',1;

        DECLARE @Detalle TABLE (
            Id BIGINT NULL, VersionFila BINARY(8) NULL, Tipo VARCHAR(3),
            Entidad NVARCHAR(120), Importe DECIMAL(20,4), Vencimiento DATE, Aportes NVARCHAR(MAX)
        );
        INSERT INTO @Detalle (Id,VersionFila,Tipo,Entidad,Importe,Vencimiento,Aportes)
        SELECT NULLIF(fila.Id,0),TRY_CONVERT(BINARY(8),fila.VersionHex,2),fila.Tipo,TRIM(fila.Entidad),fila.Importe,fila.Vencimiento,fila.Aportes
        FROM OPENJSON(@Filas) WITH (
            Id BIGINT,VersionHex VARCHAR(16),Tipo VARCHAR(3),Entidad NVARCHAR(120),Importe DECIMAL(20,4),Vencimiento DATE,Aportes NVARCHAR(MAX) AS JSON
        ) AS fila;
        IF (SELECT COUNT(1) FROM @Detalle) NOT BETWEEN 1 AND 100
            OR EXISTS (SELECT 1 FROM @Detalle AS fila GROUP BY fila.Tipo,fila.Entidad HAVING COUNT(1)>1)
            THROW 51000,N'Seleccione entidades sin duplicados para guardar.',1;

        BEGIN TRANSACTION;
        DECLARE @Id BIGINT,@Version BINARY(8),@Tipo VARCHAR(3),@Entidad NVARCHAR(120),
            @Importe DECIMAL(20,4),@Vencimiento DATE,@Aportes NVARCHAR(MAX),@DetalleGuardado NVARCHAR(MAX);
        DECLARE entidades CURSOR LOCAL FAST_FORWARD FOR
            SELECT Id,VersionFila,Tipo,Entidad,Importe,Vencimiento,Aportes FROM @Detalle ORDER BY Tipo,Entidad;
        OPEN entidades;
        FETCH NEXT FROM entidades INTO @Id,@Version,@Tipo,@Entidad,@Importe,@Vencimiento,@Aportes;
        WHILE @@FETCH_STATUS=0
        BEGIN
            IF @Id IS NOT NULL AND NOT EXISTS (
                SELECT 1 FROM dbo.ObligacionPersonalHYT AS obligacion
                WHERE obligacion.ObligacionId=@Id AND obligacion.Mes=@Mes
                    AND obligacion.Tipo=@Tipo AND obligacion.Entidad=@Entidad)
                THROW 51000,N'Una entidad ya no pertenece a la planificacion del mes.',1;
            IF @Aportes IS NULL AND @Id IS NOT NULL AND EXISTS (
                SELECT 1 FROM dbo.ObligacionPersonalHYT AS obligacion
                WHERE obligacion.ObligacionId=@Id AND obligacion.Aportes IS NOT NULL)
                THROW 51000,N'Vuelva a cargar los aportes antes de guardar la entidad.',1;
            SET @DetalleGuardado=NULL;
            IF @Aportes IS NOT NULL
            BEGIN
                DECLARE @Trabajadores TABLE (Documento NVARCHAR(40) PRIMARY KEY,Aporte DECIMAL(20,4));
                DELETE FROM @Trabajadores;
                IF ISJSON(@Aportes,ARRAY)<>1
                    THROW 51000,N'Revise los aportes individuales.',1;
                INSERT INTO @Trabajadores (Documento,Aporte)
                    SELECT aporte.Documento,aporte.Aporte
                    FROM OPENJSON(@Aportes) WITH (Documento NVARCHAR(40),Aporte DECIMAL(20,4)) AS aporte;
                IF EXISTS (
                    SELECT 1 FROM @Trabajadores AS aporte
                    LEFT JOIN dbo.TrabajadorHYT AS trabajador ON trabajador.Documento=aporte.Documento
                        AND trabajador.Tipo='PLANILLA' AND trabajador.Activo=1 AND trabajador.FechaIngreso<=EOMONTH(@Mes)
                        AND trabajador.RegimenPrevisional=@Tipo AND (@Tipo='ONP' OR trabajador.AdministradoraAFP=@Entidad)
                    WHERE trabajador.TrabajadorId IS NULL OR aporte.Aporte IS NULL OR aporte.Aporte<0
                        OR ROUND(aporte.Aporte,2)<>aporte.Aporte)
                    THROW 51000,N'Hay aportes invalidos o trabajadores ajenos a la entidad del mes.',1;
                IF EXISTS (
                    SELECT trabajador.Documento FROM dbo.TrabajadorHYT AS trabajador
                    WHERE trabajador.Tipo='PLANILLA' AND trabajador.Activo=1 AND trabajador.FechaIngreso<=EOMONTH(@Mes)
                        AND trabajador.RegimenPrevisional=@Tipo AND (@Tipo='ONP' OR trabajador.AdministradoraAFP=@Entidad)
                    EXCEPT SELECT aporte.Documento FROM @Trabajadores AS aporte)
                    THROW 51000,N'El detalle de trabajadores cambio. Vuelva a cargar el mes.',1;
                SELECT @Importe=SUM(aporte.Aporte) FROM @Trabajadores AS aporte;
                SET @DetalleGuardado=(
                    SELECT aporte.Documento,trabajador.NombreCompleto AS Nombre,
                        COALESCE(trabajador.SueldoMensual,0) AS SueldoMensual,aporte.Aporte AS Estimado
                    FROM @Trabajadores AS aporte
                    INNER JOIN dbo.TrabajadorHYT AS trabajador ON trabajador.Documento=aporte.Documento
                    ORDER BY trabajador.NombreCompleto FOR JSON PATH);
            END;
            EXEC dbo.spu_ObligacionPersonalHYT_Guardar @UsuarioId,@Tipo,@Entidad,@Mes,@Importe,@Vencimiento,
                @ObligacionId=@Id,@VersionFila=@Version,@ConservarPago=1,@DevolverId=0;
            IF @DetalleGuardado IS NOT NULL
                UPDATE dbo.ObligacionPersonalHYT SET Aportes=@DetalleGuardado
                WHERE Mes=@Mes AND Tipo=@Tipo AND Entidad=@Entidad;
            FETCH NEXT FROM entidades INTO @Id,@Version,@Tipo,@Entidad,@Importe,@Vencimiento,@Aportes;
        END;
        CLOSE entidades;
        DEALLOCATE entidades;
        COMMIT TRANSACTION;
        SELECT periodo.PlanId FROM dbo.PlanPensionHYT AS periodo WHERE periodo.Mes=@Mes;
    END TRY
    BEGIN CATCH
        IF XACT_STATE()<>0 ROLLBACK TRANSACTION;
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR(@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO
