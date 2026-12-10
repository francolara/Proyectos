-- Firma: FRANCO LARA | Create date: 09/12/2026 | Agrega el sueldo total mensual opcional para trabajadores en planilla.
USE [SistemaWebHYT];
GO
SET NOCOUNT ON;

IF COL_LENGTH(N'dbo.TrabajadorHYT', N'SueldoTotalMensual') IS NULL
    ALTER TABLE dbo.TrabajadorHYT ADD SueldoTotalMensual DECIMAL(18,2) NULL;
GO
IF OBJECT_ID(N'dbo.CK_TrabajadorHYT_SueldoTotalMensual', N'C') IS NULL
    ALTER TABLE dbo.TrabajadorHYT WITH CHECK ADD CONSTRAINT CK_TrabajadorHYT_SueldoTotalMensual CHECK (
            SueldoTotalMensual IS NULL OR (Tipo = 'PLANILLA' AND SueldoTotalMensual > 0));
GO
