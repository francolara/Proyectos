-- Firma: FRANCO LARA | Create date: 17/12/2026 | Comparte el formato del correlativo entre alta, vista previa y corrección.
USE [SistemaWebHYT];
GO
CREATE OR ALTER FUNCTION dbo.fn_Presupuesto_NumeroSerie(@Tipo NVARCHAR(20), @Secuencia BIGINT)
RETURNS NVARCHAR(40)
AS
BEGIN
    RETURN CASE WHEN @Secuencia>0 THEN
        CONCAT(CASE WHEN @Tipo=N'EMERGENCIA' THEN N'PS ' ELSE N'PPTO ' END,
            CASE WHEN @Secuencia<1000000 THEN RIGHT(CONCAT(N'000000',@Secuencia),6)
                 ELSE CONVERT(NVARCHAR(20),@Secuencia) END) END;
END;
GO
