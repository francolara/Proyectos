-- Firma: FRANCO LARA | Create date: 24/11/2026 | Lleva la cuenta CTS al maestro y migra el ultimo dato valido.
USE [SistemaWebHYT];
GO
IF COL_LENGTH(N'dbo.TrabajadorHYT', N'CuentaCts') IS NULL
BEGIN
    ALTER TABLE dbo.TrabajadorHYT ADD CuentaCts VARCHAR(14) NULL;
    IF COL_LENGTH(N'dbo.PlanPagoDetalleHYT', N'CuentaCts') IS NOT NULL
        AND COL_LENGTH(N'dbo.PlanPagoHYT', N'FechaPago') IS NOT NULL
        EXEC sys.sp_executesql N'
            UPDATE trabajador SET CuentaCts = anterior.CuentaCts
            FROM dbo.TrabajadorHYT AS trabajador
            CROSS APPLY (
                SELECT TOP (1) detalle.CuentaCts
                FROM dbo.PlanPagoDetalleHYT AS detalle
                INNER JOIN dbo.PlanPagoHYT AS periodo ON periodo.PlanId = detalle.PlanId
                WHERE detalle.TrabajadorId = trabajador.TrabajadorId
                  AND periodo.Frecuencia = ''CTS''
                  AND LEN(detalle.CuentaCts) = 14
                  AND detalle.CuentaCts COLLATE Latin1_General_100_BIN2 NOT LIKE ''%[^0-9]%''
                  AND SUBSTRING(detalle.CuentaCts, 12, 1) = ''0''
                  AND detalle.CuentaCts <> ''00000000000000''
                ORDER BY periodo.Desde DESC, periodo.PlanId DESC
            ) AS anterior;';
END;
GO
