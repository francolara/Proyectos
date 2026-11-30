-- Firma: FRANCO LARA | Create date: 24/11/2026 | Consulta las planificaciones guardadas y sus adjuntos por tipo y periodo.
USE [SistemaWebHYT];
GO
CREATE OR ALTER PROCEDURE dbo.spu_ReportePlanPagoHYT_Consultar
    @UsuarioId NVARCHAR(128), @Serie VARCHAR(10), @Desde DATE, @Hasta DATE,
    @Frecuencia VARCHAR(10)=NULL, @Buscar NVARCHAR(180)=NULL
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF dbo.fn_HYTPermiso(@UsuarioId,N'REPORTES_PLANILLAS.CONSULTAR')=0
            OR dbo.fn_HYTPermiso(@UsuarioId,N'PAGOS_PERSONAL.CONSULTAR')=0
            THROW 51000,N'No tiene permiso para consultar la planificacion.',1;
        IF @Serie IS NULL OR @Serie NOT IN ('PLANILLA','CTS','GRATIF') OR @Desde IS NULL OR @Hasta IS NULL OR @Desde>@Hasta
            THROW 51000,N'Revise el tipo y el periodo.',1;

        SELECT COALESCE((
            SELECT periodo.PlanId,periodo.NumeroPlan,periodo.Frecuencia,periodo.Desde,periodo.Hasta,
                periodo.FechaPago,periodo.ReferenciaPago,periodo.ObservacionPago,
                JSON_QUERY(periodo.AdjuntosPago) AS AdjuntosPago,
                detalle.Trabajadores,COALESCE(detalle.Importe,0) AS Importe
            FROM dbo.PlanPagoHYT AS periodo
            CROSS APPLY (
                SELECT COUNT_BIG(1) AS Trabajadores,SUM(fila.Base+fila.ImporteExtra-fila.Descuento) AS Importe
                FROM dbo.PlanPagoDetalleHYT AS fila
                WHERE fila.PlanId=periodo.PlanId AND fila.Incluido=1
                  AND (@Buscar IS NULL OR CHARINDEX(@Buscar COLLATE Latin1_General_100_CI_AI,
                       fila.Nombre COLLATE Latin1_General_100_CI_AI)>0)
            ) AS detalle
            WHERE periodo.SeriePlan=@Serie AND periodo.Desde<=@Hasta AND periodo.Hasta>=@Desde
                AND (@Frecuencia IS NULL OR periodo.Frecuencia=@Frecuencia)
                AND (@Buscar IS NULL OR detalle.Trabajadores>0)
            ORDER BY periodo.Desde DESC,periodo.NumeroPlan DESC FOR JSON PATH),N'[]') AS Datos;
    END TRY
    BEGIN CATCH
        DECLARE @ErrorMessage NVARCHAR(4000),@ErrorSeverity INT,@ErrorState INT;
        SELECT @ErrorMessage=ERROR_MESSAGE(),@ErrorSeverity=ERROR_SEVERITY(),@ErrorState=ERROR_STATE();
        RAISERROR(@ErrorMessage,@ErrorSeverity,@ErrorState);
    END CATCH
END;
GO
GRANT EXECUTE ON OBJECT::dbo.spu_ReportePlanPagoHYT_Consultar TO hyt_app_executor;
GO
